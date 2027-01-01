# excel-db-to-xlsx

[Releases](https://github.com/RKTMedia/excel-db-to-xlsx/releases) · [History](CHANGELOG.md) · [Git](https://github.com/RKTMedia/excel-db-to-xlsx/commits/main/) · [Contributing](CONTRIBUTING.md) · [Issues](https://github.com/RKTMedia/excel-db-to-xlsx/issues/new/choose)

A small Python utility that finds SQLite database files in `input_base/` and exports each database's tables to an Excel workbook in `output_base/`.

## Requirements

- Python 3.10 or later
- `pandas` and `openpyxl`

## Run

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python db_folder_to_excel.py
```

Put `.db`, `.sqlite`, or `.sqlite3` files in `input_base/` next to the script. The program creates `output_base/`, writes one `.xlsx` workbook per database, and records the last run there. Do not place personal or customer databases in the repository.

## License

RKTMedia-authored code is available under the MIT License. See [LICENSE](LICENSE).
