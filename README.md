# RPA-робот: выписки ЕГРЮЛ и свод отчётов об отгрузке

![Primo RPA](https://img.shields.io/badge/Primo%20RPA-Studio%20%2F%20Enterprise-1e88e5)
![REFramework](https://img.shields.io/badge/REFramework-C%23%20%2F%20LTools-0f9d58)
![Chrome](https://img.shields.io/badge/Web-Chrome%20%2B%20%D0%A4%D0%9D%D0%A1-ea4b71)
![Excel](https://img.shields.io/badge/Excel-ClosedXML-217346)

**Web**-робот собирает выписки ЕГРЮЛ с сайта ФНС по перечню шахт, **Excel**-робот сводит отчёты шахт об отгрузке угля в один файл.

> [!IMPORTANT]
> Параметры окружения задаёт пользователь: пути (`mainFolder`, `guidePath`, `resultFilePath`), профиль Chrome,
> адрес сайта ФНС (`addressSite`), справочник и отчёты. В репозитории только примеры и плейсхолдеры `<...>` →
> [Параметры окружения](#параметры-окружения). Реализация — на примере тестового задания «Отгрузка Евраз».

## Схема работы

```mermaid
flowchart LR
    G["Справочники.xlsx<br/>Шахты, Марка"] --> W
    subgraph W["Web-робот"]
        W1["Сайт ФНС<br/>поиск по ИНН"] --> W2["Выписка PDF<br/>в папку шахты"]
    end
    W --> E
    subgraph E["Excel-робот"]
        E1["*_ОТЧЕТ.xlsx"] --> E2["Фильтр марок<br/>сумма веса"] --> E3["Результат_<дата>.xlsx"]
    end
```

---

## Быстрый старт

| # | Шаг |
|---|---|
| 1 | Заполнить `Config.xlsx` у Web- и Excel-робота → [настройка](#настройка-configxlsx) |
| 2 | `TestEvraz\Web\project.ltp` → `Main.ltw`: выписки появятся в папках шахт внутри `mainFolder` |
| 3 | `TestEvraz\Excel\project.ltp` → `Main.ltw`: в `resultFilePath` появится `Результат_<ГГГГ.ММ.ДД_ЧЧ.ММ.СС>.xlsx` |
| 4 | Проверить логи: `SuccessExPath`, `BusinessExPath`, `SystemExPath`, `MainExPath` |

| Компонент | Требование |
|---|---|
| Primo RPA | Studio / Enterprise, версия совместима с `LTools.Workflow 1.0.6.1` |
| Google Chrome | расширение Primo RPA включено в используемом профиле |
| MS Excel | установлен |
| Сеть и права | доступ к сайту ФНС; запись в `mainFolder`, `downloadPath`, каталоги логов |
| NuGet | `ClosedXML 0.95.4`, `DocumentFormat.OpenXml 2.7.2`, `Newtonsoft.Json 13.0.4` |

---

## Параметры окружения

| Что | Параметр `Config.xlsx` | Пример |
|---|---|---|
| Корневая папка проекта | `mainFolder` | `<ваш путь>`, внутри — папки шахт |
| Каталог справочника | `guidePath` | там лежит `Справочники.xlsx` |
| Каталог результата | `resultFilePath` (Excel) | `<ваш путь>` |
| Профиль Chrome | `chromeUserDataPath`, `profileDir` | `<...>\UserData`, `Default` |
| Загрузки Chrome | `downloadPath`, `nameDownloadsFolder` | `<...>\Downloads`, `Downloads_RPA` |
| Сайт ФНС | `addressSite` | `https://egrul.nalog.ru/index.html` (по ТЗ), допустим другой |
| Процессы для завершения | `listProcesses` | `chrome` / `excel` |

| Входные данные | Как называются |
|---|---|
| Справочник `Справочники.xlsx` | листы «Шахты» (`Шахта`, `ИНН`) и «Марка» (`Марка`) |
| Отчёты шахт | `<mainFolder>\<шахта>\<шахта>_ОТЧЕТ.xlsx`, колонки «Марка», «Вес» |
| Выписки (результат Web) | `<папка шахты>\Выписка_<ГГГГ_ММ_ДД_ЧЧмм>.pdf` |

**Бизнес-правила:** транзакция — одна шахта; учитываются только шахты и марки из справочника; названия
сравниваются без учёта регистра, пробелов и «е/ё»; вес суммируется с округлением до 2 знаков;
итог — лист «Группировка»: `Шахта | Марка | Вес`.

---

## Примеры результатов

<table>
<tr>
<td width="55%"><b>Выписки ЕГРЮЛ по папкам шахт</b><br/><img src="Примеры/result_web.png"/></td>
<td width="45%"><b>Итоговый файл отгрузки</b><br/><img src="Примеры/result_excel.png"/></td>
</tr>
</table>

---

## Архитектура

```mermaid
flowchart LR
    I["Init"] --> G["GetTransactionData"]
    G --> P["Process"]
    P --> E["End Process"]
    P -.-> R["RetryCurrentTransaction<br/>SetTransactionStatus"]
```

**Транзакция — одна шахта:**

| Поле | Тип | Где используется |
|---|---|---|
| `transactionItemMine` | `String` | Web, Excel |
| `transactionFieldMarks` | `List<String>` | Web, Excel |
| `transactionFieldInn` | `String` | Web — поиск выписки на сайте ФНС |

| Проект | Воркфлоу | Назначение |
|---|---|---|
| **Web** | `01_Init\InitAllSettings`, `InitApplications` | `Config.xlsx` → `dtConfig`, проверка путей и URL, профиль Chrome |
| | `02_Transactions\*` | транзакция, повтор, статус; `BuildTransactionQueue` — чтение листов справочника |
| | `03_Process\StageWeb\Download.ltw` | поиск выписки по ИНН и сохранение в папку шахты |
| **Excel** | `03_Process\StageExcel\UnionExcel`, `UnionExcelVariants` | чтение отчёта, группировка по марке, сумма веса |
| | `03_Process\StageExcel\CreateExcel`, `FormatExcel` | файл с листом «Группировка» и форматирование |
| **Общие** | `Common\CommonExceptions`, `LogException`, `TakeScreenshot` | обработчик, логи, скриншот при системной ошибке |
| | `04_End\CloseAllApplications`, `Common\KillAllProcesses` | закрытие приложений, завершение процессов, очистка загрузок |

---

## Настройка `Config.xlsx`

Файл конфигурации у каждого робота свой: `TestEvraz\Web\Data\Config.xlsx` и `TestEvraz\Excel\Data\Config.xlsx`.
Колонки `Название | Значение | Описание`, чтение — `InitAllSettings.ltw`, перечень листов — в `Main.ltw`.

| Лист | Ключи |
|---|---|
| `Параметры` | пути и профиль Chrome → [Параметры окружения](#параметры-окружения), `listProcesses`, `addressSite` |
| `Константы` | `MaxRetryNumber`, `MaxConsecutiveSystemExceptions`, `RetryNumberGetTransactionItem`, `RetryNumberSetTransactionStatus` |
| `Исключения` | `nameLogBusiness`/`BusinessExPath`, `nameLogSystem`/`SystemExPath`, `nameLogSuccess`/`SuccessExPath`, `nameLogMain`/`MainExPath` |
| `Логи` | тексты журнала: `LogMessage_*`, `Failed*Message`, `ExceptionMessage_ConsecutiveErrors`, `MainLogExceptionMessage` |
| `Сообщения` | шаблоны с `{1}…{4}`: `messageSuccess`, `messageBusiness`, `messageSystem`, `messageMain`, `messageResult` |

> Значения путей в репозитории не заполнены — их необходимо указать для конкретного окружения перед запуском.

---

## Логирование и обработка исключений

| Ситуация | Поведение |
|---|---|
| Успех | запись в `SuccessExPath`, номер транзакции +1, сброс счётчика исключений |
| Бизнес-исключение | запись в `BusinessExPath`, переход к следующей транзакции |
| Системное исключение | скриншот в `SystemExPath`, запись в `SystemExPath`, повтор до `MaxRetryNumber` |
| `MaxConsecutiveSystemExceptions` | аварийное завершение, запись в `MainExPath` через `LogException.ltw` |
| Завершение | `CloseAllApplications` → `KillAllProcesses`, удаление папки загрузок (Web) |

---

## Диагностика

| Симптом | Решение |
|---|---|
| `Некорректный или недоступный путь в параметре ...` | проверить пути на листе «Параметры» |
| `Параметр 'addressSite' содержит некорректный URL` | указать `https://egrul.nalog.ru/index.html` |
| Выписка не скачивается | расширение Primo RPA в профиле Chrome, `chromeUserDataPath` / `profileDir` |
| `Нет необходимых страниц в справочнике` | в `Справочники.xlsx` нет листов «Шахты» / «Марка» |
| `Несоответствие названий в справочнике и папок` | сверить название шахты и её папки |
| `Нет excel-отчета! Папка: ...` | в папке шахты нет `*_ОТЧЕТ.xlsx` |
| `Проблема excel-отчета, неправильные заголовки` | в отчёте нет колонок «Марка» / «Вес» |
| Робот не видит ключ конфигурации | добавить строку на нужный лист `Config.xlsx` |

---

## Структура репозитория

```text
TestEvraz/Web/          Web-робот: Main.ltw, project.ltp, Data/Config.xlsx, Framework/
TestEvraz/Excel/        Excel-робот: та же структура
Описание/               постановка задачи и тех. документация (docx)
Примеры/                примеры результатов (png)
Тестовое задание Отгрузка Евраз/   справочник и отчёты шахт
```

**Соглашения.** Аргументы: `in_`/`out_`/`io_` + PascalCase (`in_Config`, `io_TransactionNumber`).
Переменные — префикс типа: `dt` (Dictionary/DataTable), `transaction` (поля транзакции), `str`, `int`,
`bool`, `lst`, `arr`, `exc`, `dtm`, `func`, `img`, `browser`. Тексты сообщений и пути — только в `Config.xlsx`.

---

## Ссылки

| Материал | Ссылка |
|---|---|
| Условие задачи | [Описание/Условие.docx](Описание/Условие.docx) |
| Техническая документация | [Описание/Техническая_документация_RPA.docx](Описание/Техническая_документация_RPA.docx) |
| Сайт ФНС «ЕГРЮЛ» | <https://egrul.nalog.ru/index.html> |

