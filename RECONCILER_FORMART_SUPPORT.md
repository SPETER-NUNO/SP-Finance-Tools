# Statement import behavior

The supplier reconciler accepts PDF, CSV, XLS, XLSX, XLSM, and ODS files. For workbooks with vendor-code sheet names, it parses each vendor sheet instead of selecting only the largest sheet. For PDFs, it groups extracted tables by the `ACCOUNT NUMBER: V####` headings, including statement changes partway through a page.

PDF parsing depends on selectable text and table structure. Image-only scans need OCR; irregular layouts may still need a parser adjustment or an Excel/CSV export. The import preview in the reconciler is intended to be checked before matching.

Debit/credit sign conventions and transaction classification affect the reconciliation bridge. Review the imported rows, unmatched entries, and closing balance check before using a result for audit. The software supports comparison and evidence organization; it does not replace professional accounting judgment or determine IFRS treatment.
