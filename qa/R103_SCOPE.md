# R103 scope: LEFT_OUT report file metadata only

R103 is an admin-only discovery step after R102 confirmed completed `LEFT_OUT_REPORT` and `LEFT_OUT_REPORT_2024` documents for shop 41000.

## Reads
- existing `/seller/documents/requests` entries for `LEFT_OUT_REPORT` and `LEFT_OUT_REPORT_2024`;
- only the signed-link hostname, URL scheme and filename extension are retained.

## Explicitly does not
- download report bytes;
- expose signed URLs, paths, query strings or filenames;
- create reports;
- call FBS/DBS endpoints;
- change client loss rows, notifications or reports.

## Command
`/loss_source_report_host SHOP_ID`

The next step is to whitelist the real Uzum report host observed in production, then implement a separate bounded downloader/parser for the completed LEFT_OUT file.
