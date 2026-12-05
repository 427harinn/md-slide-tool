# T-413 実機実験記録：未保存編集の保全

## 目的

PowerPoint に未保存の編集がある状態で QMD → PPTX の render が実行された場合に、未保存編集とディスク上の正式 PPTX がどうなるかを確認する。M4 v3 の未確定事項のうち「未保存編集の保全」に対応する。

## 環境と方法

- 実施日：2026-12-05
- 環境：Windows デスクトップ PC、Microsoft PowerPoint 16.0、Dev Container（VS Code から起動した通常の開発環境）で `node cli/slidegen.js render` を実行
- 対象：実験用に作成した最小プロジェクト（QMD 1ファイル＋テンプレート）。実プロジェクトのファイルではない
- 手順：
  1. PPTX を閉じた状態で render し、成功と出力ファイルの SHA-256 を記録する（ベースライン）
  2. 出力 PPTX を PowerPoint で開き、スライド1のテキストを COM 経由で書き換えて未保存状態にする（`Saved = 0` を確認）
  3. QMD の本文を変更したうえで、再度 render を実行する
  4. render の成否、ディスク上の PPTX のハッシュ、PowerPoint 内の未保存編集の状態を確認する
  5. PowerPoint 側で保存し、編集がファイルに反映されることを確認する

## 結果

- ベースライン render：終了コード 0、PPTX を生成（SHA-256 を記録）
- 未保存編集がある状態での render：**終了コード 1 で失敗**。エラーは transaction の commit 段階の `[Errno 13] Permission denied`（生成物を正式 PPTX へ置き換える rename の失敗）
- render 後のディスク上の PPTX：**ハッシュがベースラインと一致（置き換わっていない）**
- render 後の PowerPoint 内の状態：未保存編集はそのまま残存（`Saved = 0`、書き換えたテキストも保持）
- その後の PowerPoint での保存：正常に完了（`Saved = -1`）。保存後のファイルのハッシュは変化し、スライド1の XML に書き換えたテキストが含まれることを確認した

## 結論

- QMD → PPTX 方向については、対象 PPTX が PowerPoint で開かれている限り（保存済み・未保存を問わず）、render の commit は Permission denied で安全に失敗し、正式 PPTX は置き換わらず、PowerPoint 内の未保存編集も失われない。これは 2026-11-06 に実プロジェクトで観測された挙動を、実際のツールと Dev Container で意図的に再現・確認したもの。
- 失敗箇所は M3 の transaction の置き換え段階であり、生成途中物が正式ファイルに混入することはなかった。
- M4 v3 の設計（開かれている場合は render を試みず同期を止めて案内する）は、この「試みても壊れない」という下限の保証の上に立つ。

## 記録上の注意

- 本実験の対象は QMD → PPTX 方向のみ。PPTX → QMD import の最中に QMD が VS Code 上で未保存（open-dirty）のケースは未確定事項 5 のままであり、T-414 以降の範囲。
- 初回の試行では、Dev Container イメージを直接 `docker run` したため postCreate のセットアップ（`scripts/devcontainer-setup.sh`）が走らず、後処理で PIL 不足のエラーになった。本記録の結果は、VS Code から通常手順で Dev Container を起動し直した環境での再実行による。
- 1環境での観測である。共有フォルダ上のファイルや、PowerPoint の異常終了が絡むケースは未検証。
