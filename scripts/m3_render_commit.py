#!/usr/bin/env python3
"""Atomically publish the paired outputs of an M3 render."""

import argparse
import hashlib
import json
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))
from m3_core import valid_document_id, validate_assets
from m3_checkpoint import checkpoint_bytes, fingerprint_bytes, checkpoint_path, baseline_path
from m3_content import content_hash_for_pair, front_matter_hash_from_bytes
from m3_transaction import FileTransaction


def main() -> int:
    parser = argparse.ArgumentParser()
    parser.add_argument("--qmd", required=True)
    parser.add_argument("--pptx", required=True)
    parser.add_argument("--assets", required=True)
    parser.add_argument("--qmd-sha256", required=True)
    args = parser.parse_args()
    qmd = Path(args.qmd).resolve(strict=True)
    pptx = Path(args.pptx).resolve(strict=True)
    assets_path = Path(args.assets).resolve(strict=True)
    assets = validate_assets(json.loads(assets_path.read_text(encoding="utf-8")))
    document_id = assets.get("documentId")
    if assets["schemaVersion"] != 2 or not valid_document_id(document_id):
        raise ValueError("render candidate assets require schema v2 documentId")
    final_pptx = qmd.with_suffix(".pptx")
    final_assets = qmd.with_suffix(".assets.json")
    qmd_bytes = qmd.read_bytes()
    if hashlib.sha256(qmd_bytes).hexdigest() != args.qmd_sha256:
        raise ValueError("QMD changed during render; refusing to commit stale output")
    tx = FileTransaction(qmd.parent, document_id, paired_qmd_path=qmd)
    pptx_bytes = pptx.read_bytes()
    assets_bytes = assets_path.read_bytes()
    tx.stage(final_pptx, pptx_bytes)
    tx.stage(final_assets, assets_bytes)
    try:
        content_hash = content_hash_for_pair(qmd, qmd_bytes, assets_bytes)
        front_hash = front_matter_hash_from_bytes(qmd_bytes)
    except Exception:
        content_hash = None
        front_hash = None
    tx.stage(checkpoint_path(qmd.parent, document_id), checkpoint_bytes(
        document_id, "render", fingerprint_bytes(qmd_bytes, pptx_bytes, assets_bytes),
        content_hash, front_hash))
    tx.stage(baseline_path(qmd.parent, document_id), qmd_bytes)
    if hashlib.sha256(qmd.read_bytes()).hexdigest() != args.qmd_sha256:
        raise ValueError("QMD changed during render; refusing to commit stale output")
    tx.commit()
    return 0


if __name__ == "__main__":
    try:
        raise SystemExit(main())
    except Exception as exc:
        print(f"ERROR: {exc}", file=sys.stderr)
        raise SystemExit(1)
