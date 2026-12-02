# Оновлення ePDM для SOLIDWORKS (ePDM-uk, фази ревізій R/Y/G)

Версія аддона: 0.9.6. Макроси лише англійською, у текстах — назва ePDM, адреса сервера за замовчуванням — `http://localhost:5055/api`. Потрібен сервер ePDM-uk з міграцією 082 (фази R/Y/G).

Що змінилося:

- CAD-файли й креслення **зберігають власну назву** (код деталі / збірки, напр. `KR-100.SLDPRT`): макрос їх не перейменовує й не переміщує; назва має бути унікальною в базі (інакше сервер відхилить файл); ревізія записується у властивість файлу **EPDM_Revision** (`R3`, `G1`); на сервері зберігається лише поточний CAD-файл;
- перейменування — лише в SolidWorks (Rename з оновленням посилань, Pack and Go), потім Upload;
- STEP і PDF називаються з ревізією (`C0012(Кронштейн).R3.pdf`), файли попередніх ревізій зберігаються на сервері;
- Download питає, перш ніж замінити локальний файл з тією самою назвою, що відрізняється від файлу в ePDM;
- при поверненні випущеного елемента в роботу макрос Upload питає фазу нової ревізії;
- у панелі документа є поле «Phase» і кнопка «Revision phase…».

## Зміни грудня 2026 (ePDM)

- **Префікс властивостей файлів — `EPDM_`:** `EPDM_ItemId`, `EPDM_ItemNumber`, `EPDM_ContentVersion`, `EPDM_Name`, `EPDM_Mass`, `EPDM_Material`, `EPDM_Revision`. Під час Upload макрос сам переносить старі `EasyPDM_*` / `EasyPDM-Mass` у нові назви й видаляє старі. Панель документа читає й старі назви, поки файл не вивантажено заново.
- **Шаблони креслень:** якщо в основному написі є посилання `$PRP:"EasyPDM_Name"`, `$PRP:"EasyPDM-Mass"`, `$PRP:"EasyPDM_Material"` тощо — замініть їх на `$PRP:"EPDM_Name"`, `$PRP:"EPDM_Mass"`, `$PRP:"EPDM_Material"` (файли `.drwdot`/`.slddrt` редагуються лише в SolidWorks). Нові шаблони макрос EasyPDMSheetFormat зберігає як `ePDM_A3_Landscape…`; старі `EasyPDM_A3_…` розпізнаються й далі.
- **`EPDM_category` — категорія** (код із класифікатора ePDM: MET, FIX, 3D_pnt, FW, SW, PCBA, CNT, CAB, BAT, MOT, WOD, CRB, CMP, ELM, MEC, PK, PRD). **`EPDM_Type` — вид:** Виготовлювана, Покупна, Стандартний виріб, Давальницька (приймаються також англійські назви Manufactured / Purchased / Standard part / Customer-supplied). Під час Upload CAD-файлу: якщо значення є лише в ePDM — воно записується у файл; якщо лише у файлі — надсилається в ePDM; якщо різні — макрос питає (**Yes** = зберегти значення з файлу в ePDM, **No** = перезаписати файл значенням з ePDM). Вид, який ePDM уже не дозволяє змінити (елемент має файли у виділених слотах або не «В роботі»), просто записується у файл.
- **Налаштування макросів** тепер у розділі реєстру `…\VB and VBA Program Settings\ePDM\Connection`; значення зі старого розділу `EasyPDM` підхоплюються автоматично (повторний вхід не потрібен).
- Об'єкти креслення називаються `ePDM processes`, `ePDM revisions`, `ePDM logo`, `ePDM parts list`; старі `EasyPDM …` макрос видаляє й створює заново.
- Аддон і макрос аркуша — лише англійською (польську й німецьку вилучено).
- Після оновлення макросів обов'язково **перекомпілюйте обидва `.swp`** (розділ 3) — інакше SolidWorks виконуватиме старий код.

## 1. Видалити попередню версію

1. Закрийте SOLIDWORKS.
2. Відкрийте папку, куди встановлено старий аддон (наприклад, `C:\Program Files\ePDM\SolidWorks`).
3. Правою кнопкою на `uninstall.cmd` → **Запуск від імені адміністратора**.
4. Видаліть зі старої папки решту файлів (або всю папку).

## 2. Зібрати аддон

Потрібні .NET SDK 8 або новіший (https://dotnet.microsoft.com/download) та інтернет (перша збірка завантажує пакети з nuget.org).

1. Відкрийте папку `D:\Documents\ePDM\ePDM-SolidWorks-Addon-main`.
2. Двічі клацніть `build-package.cmd`.
3. Результат: папка `dist\ePDM-SolidWorks-Addon` (DLL, install/uninstall, `.bas`, інструкції) і zip поруч.

## 3. Скомпілювати макроси (.swp)

Змінено обидва макроси (Upload і Download) — скомпілюйте обидва, старий `EasyPDMDownload.swp` більше не підходить. Збережіть `.swp` у корінь папки `ePDM-SolidWorks-Addon-main` (поруч із `build-package.cmd`), скрипт сам скопіює їх у пакет.

### Upload

Файл `.swp` уміє записати лише сам SOLIDWORKS.

1. SOLIDWORKS → **Tools → Macro → New…** → збережіть як `D:\Documents\ePDM\ePDM-SolidWorks-Addon-main\EasyPDMUpload.swp`.
2. У редакторі VBA, що відкрився: **File → Import File…** → `EasyPDMUpload.bas`.
3. Видаліть порожній автоматичний модуль (`Module1`, `Macro1` або подібний): правою кнопкою → **Remove…** → **No**. Має лишитися лише модуль `EasyPDMUpload`.
4. **Debug → Compile VBAProject** — помилок бути не повинно.
5. **File → Save**, закрийте редактор VBA.
6. Так само скомпілюйте `EasyPDMDownload.swp` з `EasyPDMDownload.bas` (модуль `EasyPDMDownload`).

Перевірка: `EasyPDMUpload.swp` має важити помітно більше за ~22 KB (порожній макрос ~22 KB).

Після цього ще раз запустіть `build-package.cmd` — він покладе обидва `.swp` у `dist\ePDM-SolidWorks-Addon`.

## 4. Встановити

1. Закрийте SOLIDWORKS.
2. Скопіюйте вміст `dist\ePDM-SolidWorks-Addon` у постійну папку (наприклад, `C:\Program Files\ePDM\SolidWorks`). У ній мають бути: `EasyPDM.SolidWorks.Addin.dll`, `EasyPDMUpload.swp`, `EasyPDMDownload.swp`, `install.cmd`, `uninstall.cmd`.
3. Правою кнопкою на `install.cmd` → **Запуск від імені адміністратора**.
4. Запустіть SOLIDWORKS. Вкладка ePDM з'явиться в CommandManager (або увімкніть ePDM у **Tools → Add-Ins**).

## 5. Перевірити

- Панель документа: поля **Revision** (`R1`, `G2`…) і **Phase** (кольорове R/Y/G).
- Деталь у статусі «Випущено» → **Upload** → «Нова ревізія?» → коментар → питання про фазу (R / Y / G, порожньо — без зміни).
- У `/volume1/ePDM-data/storage/attachments/<номер>/`: один `.SLDPRT`/`.SLDASM`/`.SLDDRW` з тією самою назвою, що й локально; `.pdf`/`.step` — по одному на кожну ревізію (`…R1.pdf`, `…G1.pdf`).
- SolidWorks → File → Properties → Custom: `EPDM_Revision` = поточна ревізія.
- Кнопка **Revision phase…** активна лише для елемента «В роботі».

Якщо щось не так — надішліть журнали `%TEMP%\ePDM_macro.log` і `%TEMP%\ePDM_addin.log`.
