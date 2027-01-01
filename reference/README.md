# Interoperability checks

[Project overview](../README.md) · [Quick start](../README.md#quick-start) · [CLI](../README.md#command-line) · [Features](../FEATURES.md) · [Guide](../GUIDE.md)

Run `npm run test:interop` from the project root with Node.js 20.19+ and a Python environment containing `openpyxl`, `python-docx` and `pypdf`.

```sh
python3 -m venv .venv
.venv/bin/python -m pip install openpyxl python-docx pypdf
PYTHON=.venv/bin/python npm run test:interop
```

The script downloads six small test files from pinned revisions into a temporary directory. Set `LUOVELL_FIXTURES` to a directory containing the same basenames to run offline. The temporary directory is removed after each run.

- [Apache Luovell](https://github.com/apache/luovell/tree/ae5cfeb441b1b70ccfeecf7d29315ea0608555f2/tests/data/xlsx) supplies `NotDuplicateSharedStrings_10x100.xlsx`, `TestTemplateBasicIEnumerableFillWithFormulas.xlsx` and `TestTemplateComplexWithNamespacePrefix.xlsx`. The checks cover both cache modes, repeating rows, formulas, styles and merged ranges.
- [MiniWord](https://github.com/mini-software/MiniWord/tree/fd6f7c5b188727ef3c8b814dd57401e17733a3b3/samples/docx) supplies `TestBasicFill.docx` and `TestForeachInTablesDemo.docx`. Python reads the filled text, table cells and nested line breaks.
- [python-pptx](https://github.com/scanny/python-pptx/blob/278b47b1dedd5b46ee84c286e77cdfb0bf4594be/features/steps/test_files/font-color.pptx) supplies `font-color.pptx`. The PDF check reads slide text, sheet boundaries, Word table contents and all 1,000 data cells of a wide workbook.

The round trip also opens a newly exported workbook with openpyxl, checks native data types, cached formula results, formats and frozen panes, then resaves it for the TypeScript reader.
