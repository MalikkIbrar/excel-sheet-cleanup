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
- Comma decimals (`1.234,50`) are read when the column shows them. A column with only values like `1.200` is left as text, because it could mean 1.2 or 1200.
- A column with only values like `1,200` is read as one thousand two hundred.
- Dates like `01/02/2026` are converted only if another value in the column shows the day/month order.
- Text starting with `=` is kept as text, not run as a formula.
- Formula cells: the Clean and Problems tabs get the result Excel last saved, not the formula. If a formula has no saved result, the script stops and says which cell.

## Tests

    pip install pytest
    python -m pytest -q
