# Лабораторна робота № 12 — WPF / COM / Microsoft Word Interop
## Оцінка 90–100 балів

---

## Вимоги
| Компонент | Версія |
|-----------|--------|
| Visual Studio | 2019 / 2022 |
| .NET Framework | 4.8 |
| Microsoft Office (Word) | 2010 і вище |

---

## Підготовка шаблонів Word (.dotx)

Програма очікує файли у папці **`Templates\`** поруч із EXE (або у корені проекту).

### Список шаблонів
| Файл              | Назва             | Обов'язкові закладки / теги |
|-------------------|-------------------|-----------------------------|
| `visitka.dotx`    | Візитна картка    | Company, Name, sname, tel, mail, Position |
| `business_letter.dotx` | Діловий лист | sname, Name, Company, Position, tel, mail |
| `memo.dotx`       | Службова записка  | sname, Name, Position, Company, tel, mail |
| `resume.dotx`     | Резюме            | sname, Name, Position, tel, mail, Company |
| `certificate.dotx`| Сертифікат        | sname, Name, Company, Position, tel, mail |

### Як створити шаблон у Word

1. Відкрийте Word → Файл → Створити → порожній документ.
2. Вкладка **Розробник** (увімкніть у Параметри → Налаштувати стрічку).
3. Вставте **текстові поля форми** (Legacy Tools → Text Form Field).
4. Двічі клацніть кожне поле → у полі **Закладка** введіть ім'я (наприклад `Company`).
5. Або вставте **закладки**: Вставка → Закладка → введіть ім'я.
6. Збережіть як **Шаблон Word (*.dotx)**.

> **Порада**: для візитки скопіюйте першу картку 9 разів у таблицю 2×5 —  
> усі поля матимуть однакові імена закладок, і програма заповнить їх усі.

---

## Запуск у Visual Studio

```bash
# Клонуйте або скопіюйте файли проекту до папки
cd Lab12_WPF

# Відкрийте Lab12_WPF.csproj у Visual Studio
# або відновіть залежності вручну:
dotnet restore
dotnet build
dotnet run
```

---

## Функціонал програми (90–100 балів)

| №  | Функція |
|----|---------|
| 1  | Список доступних шаблонів у лівій панелі |
| 2  | Перегляд опису шаблону, списку полів та статусу файлу |
| 3  | Форма введення: Прізвище, Ім'я, Компанія, Телефон, E-mail, Посада |
| 4  | Створення документа Word на основі обраного шаблону (.dotx) |
| 5  | Заповнення FormFields / Bookmarks / ContentControls |
| 6  | **Пошук і заміна** (одне входження / усі входження) |
| 7  | **Збереження** за вказаним шляхом (з кнопкою «Огляд…») |
| 8  | Відображення документа у вікні Word |
| 9  | Безпечне закриття COM об'єктів (немає «витоку» процесів Word) |

---

## Структура проекту

```
Lab12_WPF/
├── App.xaml
├── App.xaml.cs
├── MainWindow.xaml          ← інтерфейс WPF
├── MainWindow.xaml.cs       ← логіка C# / COM
├── Lab12_WPF.csproj
├── README.md
└── Templates/               ← покладіть сюди .dotx файли
    ├── visitka.dotx
    ├── business_letter.dotx
    ├── memo.dotx
    ├── resume.dotx
    └── certificate.dotx
```

---

## Додавання нових шаблонів

Щоб додати власний шаблон:

1. Створіть файл `.dotx` з потрібними закладками.
2. Покладіть його у папку `Templates\`.
3. У файлі `MainWindow.xaml.cs` знайдіть список `_templates` і додайте рядок:

```csharp
new TemplateInfo(
    "Моя назва",          // відображається у списку
    "mytemplate.dotx",    // ім'я файлу
    "Опис шаблону.",      // показується у перегляді
    new[] { "Field1","Field2","tel","mail" }
),
```

---

## Опис ключових класів

### `TemplateInfo`
DTO для опису шаблону: назва, ім'я файлу, опис, масив полів.

### `MainWindow`
- `PopulateTemplateList()` — заповнює ListBox.
- `ShowPreview()` — рендерить панель перегляду.
- `btnCreate_Click()` — відкриває COM Word, завантажує шаблон.
- `FillFormFields()` — заповнює **FormFields**, **Bookmarks** та **ContentControls**.
- `PerformFindReplace()` — виконує пошук/заміну через `Word.Find.Execute`.
- `btnSave_Click()` — зберігає через `Document.SaveAs2`.
- `CloseWordObjects()` — безпечно закриває COM об'єкти.
