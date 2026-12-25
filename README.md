# PDF Extraction to Structured Data

**From a calibration certificate in PDF to data ready to use.**

A PDF certificate is easy to read, but its measurements are hard to reuse. This project comes from the need to work with those results without copying them by hand. Its main value is to turn each certificate into an Excel workbook and a JSON document that other tools can read.

The application is built with Streamlit. The certificates of the target laboratory share a fixed layout: a first page with the data of the instrument and following pages with measurement tables grouped by test. The application reads those tables with Camelot, obtains the certificate number with PyMuPDF and returns one workbook and one JSON document per certificate.

**Technologies:** Python, Streamlit, Camelot, PyMuPDF, openpyxl.

<p align="center">
  <img src="images/table-to-json.png" alt="Left, two measurement tables of a certificate, Linearity Down and Linearity Up; right, the JSON records extracted from the first table with the same values" width="900">
</p>
<p align="center"><em>Measurement tables in the PDF and the JSON records extracted from the first one. A <a href="images/PDFtoStructuredData.gif">short recording</a> shows the application.</em></p>

## How it works

1. `extract_text_for_filename` reads a fixed rectangle of the first page and searches for the pattern `C` followed by digits. The result names the output files.
2. `process_pdf_table` runs Camelot in `stream` mode on each page. The first page uses one table area; the other pages use a second area and fixed column positions. Columns other than the second and third whose first two cells are empty, such as the pass or fail marks, are removed.
3. `save_data_to_excel` writes one worksheet per page, in memory.
4. `process_workbook_from_stream` converts the workbook to JSON. The first sheet becomes `datasheet_info` (key and value pairs) and the others become `measurements`, a list of records per test group.
5. The interface offers both files for download and adds the certificate to `certificate_data.json` in the working directory.

The two scripts in `src/` were used to find the coordinates. `AreaExtractionTablePyMuPDF.py` prints every text fragment with its bounding box, and `AreaExtractionTableCamelot.py` plots the text positions of a page. Both contain the path of a certificate that is not in the repository, and the second also needs Matplotlib.

## Getting started

Python 3.11 is recommended: the pinned PyMuPDF 1.21.1 has no prebuilt packages for later versions.

```bash
git clone https://github.com/alanslzrr/PDF-Extraction-to-Structured-Data.git
cd PDF-Extraction-to-Structured-Data
python3.11 -m venv .venv
source .venv/bin/activate
pip install -r requirements.txt
streamlit run main_extract.py
```

No external service is needed. The repository contains no sample certificate; the application was checked with a synthetic two-page document in the same layout.

## Limitations

- All coordinates belong to one certificate template. Another layout requires new areas and columns.
- Only PDFs with a text layer are supported. There is no optical character recognition.
- An empty cell inside a row shifts the following values one column to the left in the JSON output.
- A group that continues on the next page without its title is lost. If its first rows contain `N/A` in the pass or fail column, the values of the following groups on that page are shifted. A repeated group title replaces the earlier one.
- Extraction accuracy has not been measured and there are no automated tests.
- `certificate_data.json` accumulates the data of every processed certificate. Git ignores this file.

## Licence

The code is released into the public domain under [the Unlicense](LICENSE). This does not cover the certificates shown in the images or the third-party libraries.
