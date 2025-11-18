# ProjectAddIn Vega

ProjectAddIn Vega — корпоративное VSTO-дополнение для Microsoft Project (MSP), помогающее проектным менеджерам формировать регламентные отчеты, синхронизировать задачи с Outlook/Word и автоматизировать коммуникации. Аддин написан на C# (.NET Framework 4.8) и разворачивается как панель ленты (Ribbon) внутри MSP.

---

## Ключевые возможности

**Отчётность**
- выгрузка план-фактных данных в Word/Excel-шаблоны, поддержка корпоративных макросов;
- авто-рассылка pdf/docx-отчетов через Outlook по заранее заданным адресатам;
- управление фильтрами и параметрами выгрузки через отдельные WinForms-диалоги.

**Синхронизация задач**
- двустороннее создание/обновление задач между MS Project и Outlook (почта + календарь);
- пакетное создание напоминаний и контрольных точек;
- мониторинг статусов задач и формирование истории изменений.

**Коммуникации и автоматизация**
- генерация согласований, писем, уведомлений по шаблонам Word;
- подсистема констант `ProjectConstants` для быстрого переключения окружений;
- скрипты деплоя (Inno Setup / ClickOnce) с поддержкой подписи.

---

## Архитектура и структура каталогов

```
ProjectAddIn_Vega_v.2/
├── Business/                 # Доменные модели, сервисы, константы
│   ├── Constants/            # Глобальные настройки, шаблоны сообщений
│   ├── Models/               # DTO: ProjectData, ReportData, TaskData
│   └── Services/             # Логика загрузки данных, формирования отчетов
├── Integration/              # Обертки над API MS Project, Outlook, Word
├── UI/                       # Ribbon и WinForms-формы (Form1-Form6, Wizard'ы)
├── Properties/               # AssemblyInfo, ресурсы, настройки
├── Resources/                # Иконки, изображения для ленты
├── ThisAddIn*.cs             # Точка входа аддина и designer-файлы
├── MSProjectVegaSetupScript.iss  # Скрипт инсталлятора Inno Setup
├── ProjectAddIn_Vega_v.2.csproj  # Основной проект
└── ProjectAddIn_Vega_v.1.sln     # Решение Visual Studio
```

### Основные компоненты
- `Business.Services.ProjectDataService` — чтение данных из MSP и подготовка структурированных DTO.
- `Business.Services.ReportService` — построение отчетных документов, взаимодействие с `WordService`.
- `Integration.MSProjectService/WordService/OutlookService` — изолируют работу с COM API, заботятся об освобождении ресурсов.
- `UI.Ribbon2` — определяет вкладку на ленте и связывает кнопки с формами.
- `FormX` — сценарные формы (загрузка отчета, отправка писем, история изменений и т.д.).
- `ThisAddIn` — регистрирует обработчики событий, инициализирует DI-контейнер (при необходимости) и конфигурацию.

---

## Технологический стек

| Компонент                | Версия / детали                          |
|-------------------------|------------------------------------------|
| .NET Framework           | 4.8                                      |
| Visual Studio            | 2019+ (Workload **Office/SharePoint**)   |
| MS Project               | 2016 или новее                          |
| Outlook/Word             | Office 2016+ (COM Interop)              |
| VSTO Runtime             | Microsoft Visual Studio Tools for Office |
| Inno Setup               | 6.x (для SetupScript)                   |

---

## Требования

- Windows 10/11 x64 с установленным Office 2016+.
- Права на установку доверенных сертификатов и запуск ClickOnce.
- (Опционально) доступ к SMTP/Exchange, если используется встроенный `EmailService`.

---

## Подготовка окружения (Quick Start)

1. **Клонирование**
   - `git clone https://github.com/<org>/Extension.git`
   - `cd Extension/ProjectAddIn_Vega_v.2`
2. **Настройка сертификата**
   - двукратно щёлкнуть `ProjectAddIn_Vega_v.1_TemporaryKey.pfx` и импортировать в *Current User → Personal*;
   - при необходимости заменить на корпоративный сертификат и обновить `csproj` (параметры `ManifestKeyFile`, `ManifestCertificateThumbprint`).
3. **Сборка в Visual Studio**
   - открыть `ProjectAddIn_Vega_v.1.sln`;
   - выбрать конфигурацию `Debug|Any CPU` (или нужную платформу `x86/x64`);
   - выполнить `Rebuild`.
4. **Публикация**
   - `Build → Publish ProjectAddIn_Vega_v.2...` (ClickOnce) или `msbuild ProjectAddIn_Vega_v.2.csproj /t:Publish /p:Configuration=Release`;
   - для MSI-установки собрать `MSProjectVegaSetupScript.iss` через Inno Setup.
5. **Установка и проверка**
   - запустить ClickOnce-инсталлятор (или MSI) на таргетной машине;
   - открыть Microsoft Project → новая вкладка «Vega» должна появиться автоматически.

---

## Конфигурация

- Основные константы (пути шаблонов, адреса SMTP, учетные данные) задаются в `Business/Constants/ProjectConstants.cs`.
- Для чувствительных данных рекомендуется:
  - использовать защищенный раздел (Windows Credential Manager, Azure Key Vault, локальные .config-трансформации);
  - не коммитить реальные пароли/сертификаты — задействовать пользовательские `app.config` или `user.config`.
- Локализация: строки UI можно вынести в `Resources.resx` для многоязыковой поддержки.

---

## Сборка, тесты и проверка качества

- **Сборка**  
  `msbuild ProjectAddIn_Vega_v.2.csproj /p:Configuration=Release /p:Platform=\"AnyCPU\"`

- **Юнит-тесты**  
  Тесты `EmailServiceTest.cs` реализованы в рамках MSTest/NUnit (обновите при необходимости). Запуск:
  ```
  dotnet test ProjectAddIn_Vega_v.1.sln
  ```

- **Smoke-тест** (ручной)
  1. Создать тестовый план в MSP.
  2. Через вкладку «Vega» выгрузить отчет и отправить почтой.
  3. Проверить наличие задачи в Outlook и корректность статусов.

---

## Деплой и релизы

- **ClickOnce**  
  - Артефакты: `bin/<Configuration>/app.publish`.  
  - Настройте `PublishUrl` и `InstallUrl` в `csproj` для корпоративных серверов.

---

## Отладка и устранение проблем

- Используйте `Debug`-сборку и включите `System.Diagnostics.Trace` для сервисов интеграций.
- При «подвисании» COM-объектов убедитесь, что все ссылки освобождаются посредством `try/finally`.
- Проблемы с правами сертификата: запускайте Visual Studio «от имени администратора» или установите сертификат в нужное хранилище вручную.
- Для диагностики ClickOnce см. `%LOCALAPPDATA%\Apps\2.0\...` и `dfshim.dll` логи в Event Viewer.
