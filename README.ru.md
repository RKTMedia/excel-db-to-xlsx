# excel-db-to-xlsx

[Релизы](https://github.com/RKTMedia/excel-db-to-xlsx/releases) · [История](CHANGELOG.md) · [Git](https://github.com/RKTMedia/excel-db-to-xlsx/commits/main/) · [Участие](CONTRIBUTING.md) · [Issues](https://github.com/RKTMedia/excel-db-to-xlsx/issues/new/choose)

Небольшая Python-утилита: находит SQLite-базы в `input_base/` и экспортирует таблицы каждой базы в Excel-книгу в `output_base/`.

## Требования

- Python 3.10 или новее
- `pandas` и `openpyxl`

## Запуск

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -r requirements.txt
python db_folder_to_excel.py
```

Поместите файлы `.db`, `.sqlite` или `.sqlite3` в `input_base/` рядом со скриптом. Программа создаст `output_base/`, сформирует отдельную книгу `.xlsx` для каждой базы и сохранит там журнал последнего запуска. Не помещайте личные или клиентские базы в репозиторий.

## Лицензия

Авторский код RKTMedia распространяется по MIT. См. [LICENSE](LICENSE).
