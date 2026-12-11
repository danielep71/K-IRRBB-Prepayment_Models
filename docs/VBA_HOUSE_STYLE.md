# VBA house style

Requirements for all VBA source. The first modules (#42) have not yet been compiled in Excel.

- Use Option Explicit, four-space indentation and typed variables. Role prefixes: CORE_, PREPAY_, WB_, TEST_. Core standard modules use Option Private Module.
- Lay out every module and procedure in the house style: CRLF line endings; 79-column comment banners; a component header, and on every procedure a centred title banner and a header with the nine fields PURPOSE, WHY THIS EXISTS, INPUTS, RETURNS, BEHAVIOR, ERROR POLICY, DEPENDENCIES, NOTES and UPDATED (a private procedure of at most 15 code lines may keep only PURPOSE, UPDATED and the fields that say something); body sections DECLARE (`Const PROC_NAME`, then aligned declarations with a trailing comment each), INITIALIZE, one section per step, EXIT PROCEDURE and ERROR HANDLER; a one-line intent comment at four spaces above the code at eight; one statement per line, `Next` with its counter and `vbNullString` rather than `""`. Where a rule here and the house style differ on layout, the house style wins.
- Spell each name, keywords included, one way in the whole build. The VBE keeps one casing per name for the project, so a name spelled `SOURCE` in one module and `Source` in another comes back with one spelling and the source round trip fails; `tools/components.py stage` refuses such a build.
- State units, bounds, outputs, assumptions and failure behaviour at public boundaries. List every supported facade signature in [`docs/PUBLIC_API.txt`](PUBLIC_API.txt).
- Keep core independent of Excel/UI. Avoid implicit coercion, locale-dependent parsing, unqualified worksheet references and hidden unit conversion.
- Validate before writing outputs; invalidate stale results on failure. Never present partial results as current.
- Capture primary failure before cleanup. Restore only state owned by the operation and report cleanup failure separately. Avoid broad On Error Resume Next.
- Preserve immutable parameter sets with data/code provenance; no silent recalibration during export/scoring.
- Exported VBA and companion form binaries become authoritative source. Preserve headers/encoding. Synchronizers must distinguish exported attributes from editable document-module code.
- Require meaningful boundary/error tests and independent references. Static checks cannot establish VBA compilation or execution.

See [architecture](REPOSITORY_STRUCTURE.md), [installation](../INSTALLATION.md) and [contribution guide](../CONTRIBUTING.md).
