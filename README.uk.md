<p align="center"><img src="EasyPDM.Web/public/favicon.svg" alt="Логотип ePDM" width="110"></p>

# ePDM — PDM-система для CAD-файлів

[English](README.en.md) | **Українська**

[![Release](https://img.shields.io/github/v/release/pawelcel/EasyPDM?label=release)](https://github.com/pawelcel/EasyPDM/releases/latest) [![License: MIT](https://img.shields.io/github/license/pawelcel/EasyPDM)](LICENSE) [![Tests](https://img.shields.io/github/actions/workflow/status/pawelcel/EasyPDM/build.yml?branch=main&label=tests)](https://github.com/pawelcel/EasyPDM/actions/workflows/build.yml) [![Wiki](https://img.shields.io/badge/docs-wiki-blue)](https://github.com/pawelcel/EasyPDM/wiki) [![YouTube](https://img.shields.io/badge/YouTube-video_series-FF0000?logo=youtube&logoColor=white)](https://www.youtube.com/playlist?list=PLe2vSF7-ieUA)

> **ePDM (українська збірка).** Базується на EasyPDM 0.9.8 ([pawelcel/EasyPDM](https://github.com/pawelcel/EasyPDM),
> ліцензія MIT). Мови інтерфейсу — українська (за замовчуванням) і англійська; польську та
> німецьку вилучено. Розділ «Клієнти» називається «R&D відділ», функцію «Ціна» та вікно
> «Переклад назви» прибрано. Деталі та збірки мають **категорію** з класифікатора (MET, FIX,
> 3D_pnt, FW, SW, PCBA, CNT, CAB, BAT, MOT, WOD, CRB, CMP, ELM, MEC, PK, PRD), пов'язану з
> властивістю файлу SolidWorks `EPDM_category`, а **вид** — з властивістю `EPDM_Type`.
> Властивості файлів SolidWorks мають префікс `EPDM_` (раніше `EasyPDM_`). Повідомлення сервера
> показуються українською. Технічні подробиці — у [`TECHNICAL.uk.md`](TECHNICAL.uk.md).

**Безкоштовна PDM-система для невеликих інженерних команд, яку ви розгортаєте у себе.**
Номери деталей, ревізії, статуси, готова специфікація (BOM) і основні написи креслень, що
заповнюються самі, — прямо з SolidWorks, FreeCAD і SolidCraft. Більше ніяких
`kronshtein_v3_FINAL_TOCHNO.SLDPRT` на спільному диску й запитань «яка версія актуальна?».

**[⬇ Завантажити останній реліз](https://github.com/pawelcel/EasyPDM/releases/latest)** ·
**[Спробувати демо](https://easypdmdemo.celmer.info/)** (вхід `admin` / `admin`, щоденне скидання) ·
**[Дивитися відео](https://www.youtube.com/playlist?list=PLe2vSF7-ieUA)**

## Чому ePDM

- **Один номер — одна історія** — кожна Деталь і Збірка отримує власний номер, ревізію,
  статус і запис про те, хто що змінив і коли.
- **Надсилання та отримання з CAD-програми** — один клік вивантажує деталь або цілу збірку,
  один клік повертає її з усіма компонентами.
- **Миттєва специфікація** — кожна збірка показує свої компоненти з кількістю, матеріалом,
  виробником і номерами для замовлення, готові до експорту в CSV.
- **Креслення заповнюються самі** — назва, номер креслення, ревізія, матеріал, технологічні
  операції, логотип компанії, а на складальних кресленнях — специфікація, пронумерована так
  само, як позиційні виноски.
- **Статуси, перевірки й блокування** — в роботі → на перевірці → випущено, і ніхто не
  перезапише те, над чим працює хтось інший.
- **Ваше, на вашому комп'ютері** — без хмарного облікового запису, без підписки, відкритий
  код (MIT).

## Працює з вашою CAD-програмою

| CAD-програма | Що ви отримуєте |
|---|---|
| **SolidWorks** | Надбудова з вкладкою ePDM і панеллю документа, аркуші креслень — [репозиторій](https://github.com/pawelcel/EasyPDM-SolidWorks-Addon) · [wiki](https://github.com/pawelcel/EasyPDM-SolidWorks-Addon/wiki) |
| **FreeCAD** | Робоче середовище ePDM з панеллю документа, аркуші креслень — [репозиторій](https://github.com/pawelcel/EasyPDM-FreeCAD-Addon) · [wiki](https://github.com/pawelcel/EasyPDM-FreeCAD-Addon/wiki) |
| **SolidCraft** | Плагін і супровідний застосунок — [репозиторій](https://github.com/pawelcel/EasyPDM-SolidCraft-Addon) · [wiki](https://github.com/pawelcel/EasyPDM-SolidCraft-Addon/wiki) |
| Autodesk Inventor | Макроси Upload і Download, більше не розвиваються — [подробиці](EasyPDM.Inventor/README.md) |

Усе інше — браузерний застосунок, каталоги, специфікація — однакове незалежно від того, у
чому ви проєктуєте.

## Швидкий старт

1. **Один раз установіть сервер** на будь-якому комп'ютері в компанії, який постійно
   увімкнений:
   - **Windows** — запустіть `EasyPDM_Windows_v<версія>.exe` з
     [останнього релізу](https://github.com/pawelcel/EasyPDM/releases/latest); майстер
     зробить решту.
   - **Docker** —
     ```bash
     git clone https://github.com/pawelcel/EasyPDM.git && cd ePDM && ./install-easypdm-docker.sh
     ```
   - **Linux без Docker** — пакет `.tar.gz` з того самого релізу,
     [покроково на wiki](https://github.com/pawelcel/EasyPDM/wiki/Installation).
2. **Відкрийте `http://localhost:5000`** (або адресу цього комп'ютера з іншої машини) і
   увійдіть як `admin` / `admin` — потім змініть цей пароль. На вас чекає зразковий проєкт.
3. **Додайте свою CAD-програму** — установіть надбудову з таблиці вище й увійдіть із неї.

Решта команди просто відкриває цю адресу в браузері.

> Для українського інтерфейсу встановлюйте сервер із цієї збірки (ePDM-uk), а не з
> оригінальних релізів: збірка відрізняється лише фронтендом (`EasyPDM.Api/wwwroot/`) і
> текстами зразкового проєкту, тож процедура встановлення та сама — див. «Як запустити» в
> [`TECHNICAL.uk.md`](TECHNICAL.uk.md).

## Дізнатися більше

- 📖 **[Wiki](https://github.com/pawelcel/EasyPDM/wiki)** (англійською) — зі знімками екрана:
  [Installation](https://github.com/pawelcel/EasyPDM/wiki/Installation) ·
  [Using ePDM](https://github.com/pawelcel/EasyPDM/wiki/Using-EasyPDM) ·
  [CAD Integrations](https://github.com/pawelcel/EasyPDM/wiki/CAD-Integrations) ·
  [Settings](https://github.com/pawelcel/EasyPDM/wiki/Settings) ·
  [Technical Overview](https://github.com/pawelcel/EasyPDM/wiki/Technical-Overview)
- ▶️ **[Серія відео](https://www.youtube.com/playlist?list=PLe2vSF7-ieUA)** — почніть із
  [1. What a PDM is and why ePDM](https://youtu.be/OaqyJQCHkt4)
- 🛠 **Адміністраторам і розробникам** — архітектура, API та подробиці сервера в
  [`TECHNICAL.uk.md`](TECHNICAL.uk.md)
- 📝 **Що нового** — [`CHANGELOG.md`](CHANGELOG.md) (англійською)

## Про проєкт

Автор оригінального EasyPDM — інженер-конструктор, який добре знав, чого йому бракує в роботі
з CAD-файлами. Код він не писав сам: його написав Claude, ШІ-модель від Anthropic, за його
вимогами. ePDM створювався для власного використання, і оскільки він працює, автор
вирішив ним поділитися.

Знайшли помилку в оригіналі або чогось бракує? [Створіть issue](https://github.com/pawelcel/EasyPDM/issues).
Якщо ePDM заощаджує вам час, можете
[пригостити автора кавою](https://buymeacoffee.com/easypdm). Ліцензія [MIT](LICENSE).
