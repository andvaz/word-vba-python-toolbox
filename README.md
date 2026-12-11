# word-vba-python-toolbox

Набор макросов VBA и Python-скриптов для автоматизации обработки, форматирования и анализа документов в **Microsoft Word**.

## Состав инструментов

| Инструмент | Папка | Стек | Назначение |
| :--- | :--- | :--- | :--- |
| **CountMedicalPhrases** | [`count-medical-phrases/`](./count-medical-phrases/) | VBA (`RegExp`, `UserForm`) | Подсчёт вхождений «ОМС», «ВМП ОМС» и «ВМП бюджет» («ВМП2») по всему документу с выводом в немодальное окно (`vbModeless`). |
| **MedicalSheetsFormatter** | [`medical-sheets-formatter/`](./medical-sheets-formatter/) | VBA (`RegExp`) | Очистка и фильтрация таблиц в *Листе врачебных назначений* (`FormatPrescriptionSheet`) и *Листе выполнения назначений* (`FormatExecutionSheet`). |
| **FormatScheduleAptos10** | [`schedule-formatter/`](./schedule-formatter/) | VBA | Приведение текста и таблиц графика к единому стандарту (`Aptos 10 pt`, выравнивание по центру, сетка `0,5 pt`, удаление пустых абзацев). |
| **SplitSchedule** | [`split-schedule/`](./split-schedule/) | VBA + Python (`python-docx`) | Разбиение сводного графика операций по отдельным операционным на альбомные листы А4 с повторяющейся шапкой и подписью. |

---

## Общие правила установки VBA-модулей в Word

> **Важно по кодировке:** все файлы `.bas` и `.frm` в репозитории хранятся в кодировке **Windows-1251 (CP1251)** с окончаниями строк `CRLF` для корректного импорта кириллицы в VBA-редактор русской версии Windows.

1. Откройте Microsoft Word и нажмите **`Alt + F11`** (редактор Visual Basic).
2. В окне **Project** выберите шаблон **`Normal`** (чтобы макросы были доступны во всех документах Word) или конкретный документ.
3. Нажмите **File → Import File...** (`Ctrl + M`) и выберите нужный `.bas` (и `.frm`, если есть) файл.
4. Закройте редактор (`Alt + Q`).
5. Для запуска нажмите **`Alt + F8`**, выберите макрос и нажмите **Выполнить** (либо вынесите кнопку макроса на *Панель быстрого доступа*).

---

## Настройка гибридного инструмента (VBA + Python)

Для работы модуля **`split-schedule`**:
1. Установите Python 3 и библиотеку `python-docx`:
   ```bash
   pip install -r split-schedule/requirements.txt
   ```
2. Скопируйте `split-schedule/split_schedule.py` в постоянную папку (например, `C:\Scripts\split_schedule.py`).
3. Импортируйте `split-schedule/RunSplitSchedule.bas` в Word (`Alt + F11` → `Ctrl + M`) и при необходимости поправьте константу `scriptPath` в начале модуля.
