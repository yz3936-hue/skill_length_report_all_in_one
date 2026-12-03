# LengthReport V22 — selectable pages + Physical/Spacing All Layers

先讀「V22更新說明.txt」，完整安裝與測試見「使用說明.txt」。獨立完整套件，勿混用 V14/V16/V21 檔案。

- Default installation: `C:/Cadence/LengthReport_v22`
- Load `lengthreport.il`, run `llexport`; a selection window lists 8 CM pages.
- Electrical pages (Min/Max, Total Etch, Diff Pair, Relative Delay): V21 flow unchanged,
  one Analyze per page, routing preflight and DRAFT rules unchanged.
- Constraint pages (Physical/Spacing CSet and Net, All Layers): no Analyze, Expand All Rows,
  Spacing adds Show All Columns. Identified by full CM path; collapsed rows or a missing
  Spacing column group stop publication.
- Constraint-only runs skip the routing question and never produce a DRAFT.
- One workbook, one sheet per selected page. Selection is remembered per Windows user.
- Constraint-only run verified on Allegro 17.4 S037 (cell-by-cell match with manual export).
  Mixed Electrical+constraint run, cancel, other boards and 25.1 still need validation.
