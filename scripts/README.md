# Local document production

Run from the repository root with Python 3.10+:

```sh
python scripts/build_plan.py
python scripts/build_plan.py --refresh-snapshot
python scripts/build_plan.py --format all
python scripts/build_plan.py --format docx --reference-doc /path/to/approved-template.docx
python scripts/build_plan.py --strict
```

Word/PDF require Pandoc; PDF additionally requires XeLaTeX. The build folder is ignored by Git. No CI upload or publication is configured. Run only in an authorized environment. Outputs are draft review copies, not approved documents.

The script assembles the seven ordered front matter/chapter/reference files and numbered appendices, writes a QA report, optionally refreshes the tracked consolidated snapshot, and generates Word/PDF with a table of contents. Update Word TOC fields in Word if necessary.

QA is heuristic: missing sources, missing local image files, common placeholders, possible duplicate numeric captions and missing Appendix E. It does not certify cross-references, automatically renumber existing captions, validate technical facts or guarantee USACE formatting. Review numbering and references manually; use an approved Word reference template and validate PDF layout separately. Relative image paths should resolve from working_plan or repository root for export; normalize appendix-relative paths before adding assets. Strict mode blocks exports on warnings.

Do not edit generated files as source. Reconcile reviewer changes into modular Markdown and rebuild.
