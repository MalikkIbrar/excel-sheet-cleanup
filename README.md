# Excel sheet cleanup (Python demo)

Demo with made-up data. Not client work.

Reads the first tab of an `.xlsx` file and adds two tabs:

- **Clean**: extra spaces removed, text numbers and clear text dates converted.
- **Problems**: duplicate rows and rows with an empty cell, with the original row number and the reason.

The original tab is not edited.

![Before, Clean and Problems tables](docs/result.png)

## Run

    pip install openpyxl
    python clean.py input.xlsx output.xlsx

## Rules and limits

- A column is converted only when every filled cell in it is a number (or a clear date).
- Values with a leading zero, such as phone numbers, stay as text.
- A dot is read as the decimal mark, so European `1.200` would be read wrongly.
- Dates like `01/02/2026` are converted only if another value in the column shows the day/month order.
- Text starting with `=` is kept as text, not run as a formula.

## Tests

    pip install pytest
    python -m pytest -q
