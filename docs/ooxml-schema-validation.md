# OOXML Schema Validation (Open XML SDK)

PPTForge keeps two complementary layers:

1. `src/pptforge/gates/ooxml.py` — fast, dependency-free structural/security pre-check
   (ZIP integrity, required parts, relationship targets, slide mapping, size/path limits).
2. `src/pptforge/gates/ooxml_schema.py` — authoritative schema/semantic validation via
   the Microsoft Open XML SDK wrapper `ooxml-validate` (or `OOXMLValidatorCLI`).

## Why not grow the Python validator into a full schema checker?

Reimplementing ECMA-376 schema validation in Python duplicates the mature Open XML SDK
and will drift. The Python check stays limited to fast fail-fast and ZIP security checks;
full schema validation is delegated to the SDK-backed CLI.

## Usage

```python
from pptforge.gates.ooxml_schema import (
    SchemaValidatorUnavailable,
    validate_pptx_schema,
)

try:
    report = validate_pptx_schema("deck.pptx")
except SchemaValidatorUnavailable:
    ...  # explicitly report "not checked", never silently pass
```

Configure a custom validator command with `PPTFORGE_OOXML_VALIDATOR`. The adapter invokes
`<validator> <pptx>` and expects `ooxml-validate` JSON output:

```json
{"format": "Microsoft365", "sdkVersion": "3.5.1", "results": [
  {"file": "deck.pptx", "valid": false, "errors": [
    {"id": "Sch_UndeclaredAttribute", "type": "Schema",
     "description": "...", "partUri": "/ppt/slides/slide1.xml",
     "xpath": "/p:sld[1]"}
  ]}
]}
```

Exit codes are part of the contract: `0` clean, `1` validation errors, `2` tool failure.
A missing validator, non-JSON output, empty `results`, or an inconsistent exit code raises
`SchemaValidationError`; none of these are treated as a pass.
