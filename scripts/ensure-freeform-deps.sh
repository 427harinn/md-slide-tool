#!/usr/bin/env bash
set -euo pipefail

# The Dev Container image installs PyYAML, but a running container can outlive
# the image revision. Check the same interpreter used by render scripts and
# repair that environment before the MCP server can invoke freeform rendering.
if ! python3 -c 'import yaml' >/dev/null 2>&1; then
    python3 -m pip install --no-cache-dir PyYAML
fi

python3 -c 'import yaml; print(f"PyYAML {yaml.__version__} ready")'
