# Datasheet Part Number Generator (Desktop)

A local Python/Tkinter desktop application for extracting text from manufacturer PDFs, building and editing ordering-code rules, enumerating theoretical part numbers, and exporting structured Excel catalogs.

## Start on Windows

1. Install **Python 3.10+** from <https://www.python.org/downloads/windows/> (enable **Add Python to PATH** during setup).
2. Extract this entire ZIP into a normal folder.
3. Double-click **Start_Windows.bat**. The first launch installs PyMuPDF and openpyxl into a local `.venv` folder.
4. Click **Load SG73S Example** and **Check Rules** to reproduce **27,098** theoretical combinations, or click **Open PDF** for your own datasheet.
5. Review/edit the **Rules (editable JSON)** tab. Click **Preview**, then **Export Excel**.

To produce a Windows `.exe` on your own Windows PC, run **Build_Windows_EXE.bat** after the first successful launch. The built EXE is under `dist/DatasheetPartGenerator/`. A Windows EXE is not included in this ZIP.

## Datasheets from other manufacturers

**Offline:** The app extracts the selectable PDF text locally. You can load or edit a JSON rule set that describes the manufacturer's actual coding segments and constraints. It does not automatically infer accurate ordering rules from arbitrary PDFs offline.

**AI-assisted (optional):** Enter your own **OpenAI API key** in the window and click **Draft Rules from PDF with AI**. The app asks for confirmation, then uploads up to 105,000 characters of extracted datasheet text to the OpenAI API, and loads the resulting draft into the JSON editor. The API call requires internet access, a model your API account can use, and is billed separately by OpenAI. Keys are *not saved*. The default model is `gpt-4.1`; you may change it. The app does not perform OCR: image-only PDFs must be OCR-converted first.

**Very important:** Automatically drafted rules can omit footnotes, incorrectly connect codes, exclude valid numeric ranges, or produce impossible codes. Verify the latest manufacturer datasheet, tables, ordering chart, and series restrictions. **The generated output is a theoretical candidate catalog, not a verified list of in-stock/available/orderable catalog SKUs.** Manufacturer confirmation, individual manufacturer SKU lookup, and live stock status are *not implemented*. The UI never labels candidates as commercially verified. This limitation matters especially for allowed resistance ranges, tolerance/size restrictions, E24/E96 series, and plating/packaging exceptions.

## Excel output

- **Generated Parts:** PartNumber, manufacturer, series, code components, documented features (when represented in rules), status, PDF source and source pages.
- **Summary:** number of candidates, groups and source.
- **Rules and Sources:** full input rules JSON for auditability.

Empty/unknown features are not fabricated. Values included in a manually or AI-authored rule set have not been automatically reconciled with a manufacturer's live website.

## Rule format

The sample `examples/SG73S_rules.json` is a complete worked example. The main keys are:

- `manufacturer`, `series`, `part_number_format`, `source_url`, `source_pages`
- `common_features`: attributes inherited by every candidate.
- `segments`: ordered segments, each with `id`, `column`, and `options` containing `code` and optional `display`, `features`, and `allowed_when`.
- `rules`: `when`, `allowed`, and `blocked` conditions across segments.
- `feature_rules`: conditional features keyed by `when`.

Example:

```json
{
  "manufacturer": "Example Corp",
  "series": "AB",
  "part_number_format": "{series}{size}{packaging}",
  "source_url": "https://manufacturer.example/datasheet.pdf",
  "source_pages": "2-3",
  "common_features": {"Component Type": "Resistor"},
  "segments": [
    {"id": "size", "column": "Size Code", "options": [{"code": "04"}, {"code": "06"}]},
    {"id": "packaging", "column": "Packaging Code", "options": [{"code": "T"}, {"code": "B"}]}
  ],
  "rules": [
    {"when": {"size": ["04"]}, "allowed": {"packaging": ["T"]}}
  ]
}
```

This example produces `AB04T`, `AB06T`, `AB06B`, all with theoretical status.

Options are generated in the order listed; for `allowed_when`, the referenced segment should occur earlier than the restricted segment. The part-number format can arrange codes in another order independently of expansion order.

## Safeguards

- Defaults to a maximum of **500,000** candidates per export. The GUI limit can be adjusted if needed, but Excel has a maximum of 1,048,576 rows per sheet.
- Checks duplicate full part numbers.
- Preserves segment codes as strings (`001` remains `001`).
- Adds a clear `Validation Status` on every generated row.
- Uses local files by default; AI only transmits PDF text after your explicit confirmation.

## Support scope

Windows 10/11 with Python 3.10+ is the main target. Python/Tkinter may also work on macOS and Linux by running `python app.py` after `pip install -r requirements.txt`.
