# ktp — экстрактор данных из карт технологических процессов

Инструмент для извлечения и обобщения данных из типовых карт технологических процессов (КТП) ОАО «РЖД» / Восточно-Сибирской дирекции.

## Назначение

По множеству файлов КТП (.doc / .docx) формируется сводная таблица:

| № КТП | Цех / участок | Наименование работы | Объект | Вид ТО / ремонта | Ед. изм. | Оборудование, инструмент, ЗИП, материалы |
| --- | --- | --- | --- | --- | --- | --- |

**Правило:** одна техкарта = одна строка.

## Функции

* Парсинг шапки КТП по сноскам: цех, работа, объект, вид ТО/ремонта, единица измерения
* Извлечение столбца «Оборудование…» без заголовков и дублей
* Выгрузка в Excel / CSV
* Рекурсивный поиск всех КТП в папке и подпапках

## Как запустить (без установки Python) — EXE

1. Скачайте `ktp-extractor-0.5.exe` из [Actions → Artifacts](https://github.com/papa-gadim/ktp/actions) (после сборки) или Releases.
2. Положите exe рядом с папкой(ами) КТП **или** скопируйте КТП в одну папку.
3. Запустите в командной строке:

```bat
ktp-extractor-0.5.exe
```

(обработает текущую папку рекурсивно, результат — `ktp_summary.xlsx`)

Или укажите пути:

```bat
ktp-extractor-0.5.exe "D:\КТП\2024" "D:\КТП\2025" -o summary.xlsx
```

**Важно:** файлы `.doc` (старый формат Word) конвертируются через установленный Microsoft Word. LibreOffice не нужен. `.docx` читаются напрямую.

## Как запустить из исходников (Python)

```bash
python -m venv .venv
source .venv/bin/activate   # Windows: .venv\Scripts\activate
pip install -r requirements.txt
python src/extract_ktp.py path/to/folder -o result.xlsx
# или без аргументов — текущая папка
python src/extract_ktp.py
```

## Сборка EXE локально (Windows)

```bat
pip install -r requirements.txt pyinstaller
pyinstaller --onefile --name ktp-extractor-0.5 --console src/extract_ktp.py
```

Артефакт появится в `dist/`.

## Ссылки

* Репозиторий: https://github.com/papa-gadim/ktp
* Протокол разработки: https://github.com/papa-gadim/AI-relay
