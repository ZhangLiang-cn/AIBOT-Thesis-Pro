#!/usr/bin/env bash
set -euo pipefail
ROOT="$(cd "$(dirname "${BASH_SOURCE[0]}")/.." && pwd)"
PYTHON="${PYTHON:-python3}"
TMP="$(mktemp -d)"
trap 'rm -rf "$TMP"' EXIT
"$PYTHON" "$ROOT/scripts/thesis_assistant.py" doctor
set +e
"$PYTHON" "$ROOT/scripts/thesis_assistant.py" setup > "$TMP/setup-consent.json" 2>&1
SETUP_CODE=$?
set -e
if [ "$SETUP_CODE" -ne 4 ]; then echo "setup consent gate failed: $SETUP_CODE" >&2; exit 1; fi
"$PYTHON" "$ROOT/scripts/thesis_assistant.py" rules-validate "$ROOT/rules/national-baseline-2025.json"
"$PYTHON" "$ROOT/scripts/thesis_assistant.py" rules-validate "$ROOT/rules/custom-template.example.json"
"$PYTHON" "$ROOT/scripts/thesis_assistant.py" inspect "$ROOT/examples/sample-thesis.docx"
"$PYTHON" "$ROOT/scripts/thesis_assistant.py" audit "$ROOT/examples/sample-thesis.docx" --rules "$ROOT/rules/national-baseline-2025.json" --output "$TMP/format-report.json"
"$PYTHON" "$ROOT/scripts/thesis_assistant.py" extract-template "$ROOT/examples/sample-thesis.docx" --output "$TMP/extracted-rules.json"
"$PYTHON" "$ROOT/scripts/thesis_assistant.py" rules-validate "$TMP/extracted-rules.json"
"$PYTHON" "$ROOT/scripts/thesis_assistant.py" reference-audit "$ROOT/examples/sample_references.ris" --output "$TMP/reference-report.json"
"$PYTHON" "$ROOT/scripts/thesis_assistant.py" citation-audit "$ROOT/examples/sample-thesis.docx" --output "$TMP/citation-report.json"
"$PYTHON" "$ROOT/scripts/thesis_assistant.py" format "$ROOT/examples/sample-thesis.docx" --rules "$ROOT/rules/custom-template.example.json" --output "$TMP/formatted.docx"
"$PYTHON" "$ROOT/scripts/thesis_assistant.py" format "$ROOT/examples/sample-thesis.docx" --rules "$ROOT/rules/custom-template.example.json" --output "$TMP/formatted.docx" --apply
if command -v libreoffice >/dev/null 2>&1 || command -v soffice >/dev/null 2>&1; then
  "$PYTHON" "$ROOT/scripts/thesis_assistant.py" export-pdf "$ROOT/examples/sample-thesis.docx" --output "$TMP/sample.pdf"
fi
printf '示例论文题目\n' > "$TMP/redaction-terms.txt"
"$PYTHON" "$ROOT/scripts/thesis_assistant.py" redact "$ROOT/examples/sample-thesis.docx" --terms "$TMP/redaction-terms.txt" --output "$TMP/blind.docx" --apply
