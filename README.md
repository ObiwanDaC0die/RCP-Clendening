# RCP-Clendening

## Mission
Complete the Risk Communication Plan for Clendening Dam for formal review. Repository organization is secondary to the deliverable.

## Source hierarchy
- Applicable verified guidance controls requirements.
- Beech Fork RCP is the reference for structure, presentation and level of detail, not project-specific facts.
- Project workshop records support findings; the summary is a synthesis.
- The measures and alternatives workbook supports formulation and selection; reconcile conflicts with the planning team.
- The modular Markdown files in `working_plan/` are the sole authoritative working narrative. Original Word/PDF drafts and `sections/` are historical reference material; consolidated Markdown and final Word/PDF are derived outputs.

## Existing folders
- working_plan/: authoritative Markdown chapters, front matter, references and appendices
- draft_document/: preserved legacy Word/PDF drafts
- sections/: historical extracted narrative and manifest
- reference_documents/: reference plan and guidance
- workshop_references/: supporting workshop records
- measures_&_alternatives_workbook/: analytical workbook
- quality_control/: review records

Start with AGENTS.md and COMPLETION_TRACKER.md. Do not add nonpublic project information to an unauthorized environment. Confirm release authorization and approved storage before expanding project content.

## Document production
Run `python scripts/build_plan.py --format all` locally in an authorized environment. See [build instructions](scripts/README.md). Generated outputs are draft copies.
