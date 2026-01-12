# MetroMap story → Excel generator

This repo currently doesn’t include the original documents referenced in your request (the MMAP example `.xlsx` and `MetroMap_Story_CVY.html`).  
To still let you generate a “similar” Excel document, this project provides a script that converts a MetroMap story HTML file into an `.xlsx` workbook:

- creates an `Overview` sheet (title, counts)
- creates a `Sections` sheet (all headings + extracted text)
- converts each HTML `<table>` into its own worksheet
- optionally starts from a **template Excel** and appends the generated sheets

## Usage

1. Put your input file(s) into this workspace, for example:
   - `MetroMap_Story_CVY.html`
   - optional template: `MMAP - MMap to publish case notifications to external systems (Sky-Recon).xlsx`

2. Install dependencies:

```bash
python -m pip install -r requirements.txt
```

3. Generate an Excel workbook:

```bash
python metromap_story_to_excel.py MetroMap_Story_CVY.html
```

4. Or generate using the MMAP example workbook as a template (recommended if you want a closer match):

```bash
python metromap_story_to_excel.py MetroMap_Story_CVY.html --template "MMAP - MMap to publish case notifications to external systems (Sky-Recon).xlsx" -o MetroMap_Story_CVY_generated.xlsx
```

## Notes

- The script refuses to overwrite an existing output file.
- Sheet names are sanitized to satisfy Excel’s naming rules.
