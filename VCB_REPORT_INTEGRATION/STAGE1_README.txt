VCB Stage 1 - diagnostic configuration only.
Keep existing V8/V9 scripts unchanged.
Place project_manifest.json, variables.json, requirements.txt in a COPY of the VCB project root.
Run Setup Manager from its own repository with:
py -3.11 -m setup_manager --manifest "C:\path\to\VCB\project_manifest.json" --project-root "C:\path\to\VCB"
Optional email check (only when installed/importable): append --check-email
Do not run --dependencies --apply yet. No Oracle connection, publication or email sending is part of this stage.
