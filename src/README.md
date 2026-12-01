# LengthReport V21 — internal ASCII spaces test

本次變更及驗證限制請先閱讀「V21更新說明.txt」。新增中間半形空格（可連續）支援；句點仍不允許，分析流程不變。

完整安裝與測試步驟見「使用說明.txt」。獨立完整套件，勿混用 V14/V16 檔案。

- Default installation: `C:/Cadence/LengthReport_v21`
- Load `lengthreport.il`, run `llexport`.
- Includes the V16 four-page currentChanged experiment; one Analyze per page.
- Read-only preflight traverses current design nets, branches and path objects.
- Multi-branch nets prompt a default-No Windows question before CM replay.
- Explicit approval permits a visibly marked, separately named DRAFT, even when
  the existing Relative Delay missing-results guard fires; this is not proof of
  Analyze success or proof that unrouted geometry caused all missing results.
- Unknown state never silently becomes complete; strict missing-results guard
  remains enabled. Source identity/cell/style validation always remains enabled.
- Draft: `board_length_DRAFT.xlsx`; normal: `board_length.xlsx`. Same-name
  overwrite, letter suffixes, file-lock protection and atomic publishing retained.
- Snapshot: six lines, `LRROUTING1`, board, state, net count, multi-branch net count,
  path count. Unknown counts are all `-1`. Approval is separate per run.
- No topology edits, no DRC mode changes, no blind waits or repeated Analyze.
- Offline tested only; Windows UI and Allegro 17.4/25.1 require user validation.
- Static connectivity is not DRC clearance or analysis completion certification.

V14 formal package and V16 add-on are unchanged. Loading this full package
registers the usual `llexport` command for the current session; load the original
V14 or restart its original configuration to revert.
