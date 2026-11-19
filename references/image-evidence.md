# Image evidence contract (v1)

The shared scripts/image_evidence.py module is packaged in both skills and must remain byte-identical. It is a local serializer/verifier, not an audit engine or uploader. It uses the standard library, keeps bounded ZIP buffers and reads each JSONL member sequentially. Existing extraction still loads native findings in memory; this change does not claim fully streaming crawl analysis.

Defaults: row_limit=50000 (strictly greater triggers), preview_rows=1000, target_bytes=8388608. Configure output.image_delivery in the producer runtime JSON; settings are recorded in the manifest. Preview rows must be positive and at most 1000. The target applies to individual image XLSX/ZIP delivery files, not an inferred server cap or a guarantee for unrelated module files. If even a compact workbook or one evidence row cannot fit the selected target, fail explicitly and retain source evidence; do not silently drop content.

The producer keeps the four existing XLSX filenames. Compact image reports carry [COMPACT_IMAGE_EVIDENCE_V1] in affected Checklist Findings and an adjacent <image-workbook-stem>.evidence.json manifest. Original Findings precede the presentation note. Displayed detail rows retain original order and existing columns. Findings count total references, displayed references, distinct nonempty Destination values and distinct nonempty Source values separately. A repeated reference remains a repeated evidence row.

The manifest schema is image-evidence-v1. It records run_id, site_name, site_url, audit_date, effective settings, source provenance, source workbook filename/SHA-256 and a checks object keyed by compact check ID. Each check records original headers, reference_rows, unique_assets, affected_pages, displayed_rows, preview, original_finding, exact displayed checklist, switching reason and parts. A part records a basename, ZIP member, compressed/uncompressed sizes, SHA-256, first_row, last_row and row_count. JSONL lines contain row (1-based ordinal) and values (original ordered values). Each ZIP is independently readable; no extraction or concatenation is required for verification. Preserve full findings.json/raw native evidence for additional fields not present in the legacy image detail schema; the manifest carries original export hashes/provenance. Do not imply that missing alt/context fields have been reconstructed.

Verify every ZIP hash, safe relative path, member, bounded expanded size, continuous row range, total count, distinct asset/page count and preview equality. URL host validation applies to all evidence rows during consolidation, not only the preview. Spreadsheet text remains literal. A modified/missing package or disagreement with the selected workbook blocks output. Recheck dependencies before publication and standalone verification.

## Consolidator usage

In the explicitly selected image source entry in run.json add:

```json
{"file":"20.1-20.2 Example_images_audit_2026-11-19.xlsx", "topic":"images_audit", "date":"2026-11-19", "image_evidence":"20.1-20.2 Example_images_audit_2026-11-19.evidence.json"}
```

Use actual selected filenames, company, date and shared run_id; the above is an example. Manifest and ZIPs reside together; their paths remain inside the selected run folder. Never discover and select unrelated manifests automatically. Legacy full-detail image workbooks without compact markers retain their existing reader contract.

For compact inputs recorded_detail_rows means full verified reference count; output details contain only the labelled preview. The validation sidecar image_evidence records exact manifest hash, per-check totals, source workbook hash and required files. delivery_files lists the final workbook, matching sidecar and all image manifests/packages relative to the run folder. Attach these together, preserving layout, and verify downloaded bytes before claiming delivery. The selected input workbook need not be redelivered with the master; its hash binding remains in the verified manifest.

Preserve the current final-pass internal G/A1 navigation and excluded GSC scope. Do not put attachment URLs or local filesystem paths into controlled internal navigation. Original template sheets, headers and notes remain. Do not add full evidence rows to the validation JSON again. Standalone verify requires the sidecar and manifest/packages at their recorded relative locations.

For any already-authorized archive dispatch include this complete delivery inventory, not only the master and sidecar. Missing permission or uploader capability is reported separately; never infer successful archival from packaging or queueing.
