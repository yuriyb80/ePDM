// Переклад повідомлень сервера українською (лише для мови інтерфейсу "uk").
//
// Сервер (EasyPDM.Api) повертає помилки звичайним англійським текстом — це навмисно не
// змінювалося, бо ці самі тексти читають CAD-макроси й аддони. Натомість фронтенд перекладає
// їх тут, перш ніж показати: шаблон англійського тексту -> український. {name} у шаблоні
// відповідає будь-якому фрагменту тексту й підставляється в переклад (значення, які самі є
// англійськими словами, як-от назви статусів, проходять через VALUE_WORDS).
//
// Невідоме повідомлення (напр. нове в оновленні оригіналу) показується як є, англійською, —
// щоб його додати, достатньо дописати рядок у MESSAGES.

const MESSAGES: [string, string][] = [
  // Загальні / авторизація
  ["Not logged in.", "Ви не увійшли в систему."],
  ["Only an administrator can change the catalogs.", "Змінювати каталоги може лише адміністратор."],
  ["Administrator rights required.", "Потрібні права адміністратора."],
  ["You do not have access to this project.", "Ви не маєте доступу до цього проєкту."],
  ["Expected multipart/form-data.", "Очікувався запит multipart/form-data."],
  ["Enter a username and password.", "Введіть ім'я користувача та пароль."],
  ["Too many failed login attempts. Try again in a few minutes.", "Забагато невдалих спроб входу. Спробуйте за кілька хвилин."],
  ["Incorrect username or password.", "Неправильне ім'я користувача або пароль."],
  ["The new password cannot be empty.", "Новий пароль не може бути порожнім."],
  ["The current password is incorrect.", "Поточний пароль неправильний."],
  ["The password must be at least {n} characters long.", "Пароль має містити щонайменше {n} символів."],
  ["This sign-in request has expired. Start again.", "Термін дії цього запиту на вхід минув. Почніть спочатку."],
  ["The sign-in was refused in the browser.", "Вхід відхилено в браузері."],
  ["This sign-in request has expired or was already answered.", "Термін дії цього запиту на вхід минув, або на нього вже відповіли."],

  // Користувачі
  ["A username is required.", "Ім'я користувача обов'язкове."],
  ["A password is required.", "Пароль обов'язковий."],
  ["A display name is required.", "Відображуване ім'я обов'язкове."],
  ["First and last name are required.", "Ім'я та прізвище обов'язкові."],
  ["Invalid role — allowed: 'admin', 'user'.", "Недопустима роль — дозволено: 'admin', 'user'."],
  ["A user with this name already exists.", "Користувач із таким ім'ям уже існує."],
  ["First and last name cannot be empty.", "Ім'я та прізвище не можуть бути порожніми."],
  ["The display name cannot be empty.", "Відображуване ім'я не може бути порожнім."],
  ["The last administrator cannot lose the administrator role.", "Останній адміністратор не може втратити роль адміністратора."],
  ["The last administrator cannot be deleted.", "Останнього адміністратора не можна видалити."],

  // Елементи
  ["The item does not exist.", "Елемент не існує."],
  ["The project does not exist.", "Проєкт не існує."],
  ["The target project does not exist.", "Цільовий проєкт не існує."],
  ["The parent item does not exist.", "Батьківський елемент не існує."],
  ["The child item does not exist.", "Дочірній елемент не існує."],
  ["Nothing can be added under this item in the structure.", "Під цей елемент у структурі нічого не можна додати."],
  ["A name is required.", "Назва обов'язкова."],
  ["The name cannot be empty.", "Назва не може бути порожньою."],
  ["Invalid item type — allowed: 'folder', 'part', 'file', 'assembly'.", "Недопустимий тип елемента — дозволено: 'folder', 'part', 'file', 'assembly'."],
  ["itemType must be 'part' or 'assembly'.", "itemType має бути 'part' або 'assembly'."],
  ["Pole 'parentId' zawiera niepoprawny identyfikator.", "Поле 'parentId' містить неправильний ідентифікатор."],
  ["Niepoprawny parentId.", "Неправильний parentId."],
  ["Pole 'properties' zawiera niepoprawny JSON.", "Поле 'properties' містить неправильний JSON."],
  ["A file can only be added to a part or an assembly.", "Файл можна додати лише до деталі або збірки."],
  ["A drawing can only be attached to a part or an assembly.", "Креслення можна прикріпити лише до деталі або збірки."],
  ["Only parts and assemblies can be duplicated.", "Дублювати можна лише деталі та збірки."],
  ["This item has no file.", "Цей елемент не має файлу."],
  ["The name can only be changed while the item is In progress.", "Назву можна змінити лише тоді, коли елемент «В роботі»."],
  ["The name cannot be changed — the item already has a file in one of the dedicated slots (CAD, drawing, PDF, 3D model), and those file names contain its name.", "Назву не можна змінити — елемент уже має файл в одному зі спеціальних слотів (CAD, креслення, PDF, 3D-модель), а назви цих файлів містять його назву."],
  ["The kind cannot be changed — the item already has a file in one of the dedicated slots (CAD, drawing, PDF, 3D model), and those file names contain its number, which depends on the kind.", "Вид не можна змінити — елемент уже має файл в одному зі спеціальних слотів (CAD, креслення, PDF, 3D-модель), а назви цих файлів містять його номер, який залежить від виду."],
  ["Only an administrator can delete items from the database completely.", "Повністю видаляти елементи з бази може лише адміністратор."],
  ["This item is locked by another user — only the owner can edit it.", "Цей елемент заблоковано іншим користувачем — редагувати його може лише власник."],
  ["The body must be a JSON object.", "Тіло запиту має бути об'єктом JSON."],
  ["Properties can only be changed while the item is In progress (except the category).", "Властивості можна змінювати лише тоді, коли елемент «В роботі» (крім категорії)."],
  ["The category must be text.", "Категорія має бути текстом."],
  ["Unknown category: {category}.", "Невідома категорія: {category}."],
  ["Invalid kind.", "Недопустимий вид."],
  ["Every name translation needs a languageId (number) and a non-empty name.", "Кожен переклад назви потребує languageId (число) і непорожньої назви."],
  ["Every process needs a name; description and id must be text and a number, or absent.", "Кожна операція потребує назви; опис та id мають бути текстом і числом або відсутні."],
  ["Process translations (texts) must be a list.", "Переклади операції (texts) мають бути списком."],
  ["Every process translation needs a languageId (number) and a non-empty name.", "Кожен переклад операції потребує languageId (число) і непорожньої назви."],

  // Статуси та блокування
  ["The check only applies to a change to 'sprawdzany' or 'wydany'.", "Перевірка стосується лише зміни на 'sprawdzany' або 'wydany'."],
  ["Invalid status — allowed: 'w_pracy', 'sprawdzany', 'wydany', 'anulowana'.", "Недопустимий статус — дозволено: 'w_pracy', 'sprawdzany', 'wydany', 'anulowana'."],
  ["Only parts and assemblies have a status.", "Статус мають лише деталі та збірки."],
  ["The status cannot change from '{from}' to '{to}'.", "Статус не може змінитися з «{from}» на «{to}»."],
  ["Only an administrator can set the status \"Released\".", "Статус «Випущено» може встановити лише адміністратор."],
  ["The status \"Released\" cannot be set — the assembly contains cancelled items: {list}.", "Статус «Випущено» неможливо встановити — збірка містить скасовані елементи: {list}."],
  ["The status \"{target}\" cannot be set — first deal with the sub-assemblies that are not yet {required}: {list}.", "Статус «{target}» неможливо встановити — спершу опрацюйте підзбірки, які ще не мають статусу {required}: {list}."],
  ["The status \"{target}\" cannot be set — these components cannot be changed: {list}.", "Статус «{target}» неможливо встановити — ці компоненти не можна змінити: {list}."],
  ["The status \"{target}\" cannot be set — these components are not yet {required}: {list}.", "Статус «{target}» неможливо встановити — ці компоненти ще не мають статусу {required}: {list}."],

  // Фази ревізій R / Y / G (ePDM-uk)
  ["The file name \"{name}\" is already used by another item: {owner}. CAD file names must be unique in the database.", "Назва файлу «{name}» уже використовується іншим елементом: {owner}. Назви CAD-файлів мають бути унікальними в базі."],
  ["The status \"{target}\" cannot be set — the assembly is in phase {phase} and these components are still in phase R: {list}.", "Статус «{target}» неможливо встановити — збірка у фазі {phase}, а ці компоненти ще у фазі R: {list}."],
  ["Invalid revision phase — allowed: 'R', 'Y', 'G'.", "Недопустима фаза ревізії — дозволено: 'R', 'Y', 'G'."],
  ["Only parts and assemblies have a revision phase.", "Фазу ревізії мають лише деталі та збірки."],
  ["Only an administrator can correct the revision phase.", "Коригувати фазу ревізії може лише адміністратор."],
  ["The revision phase can only be chosen while the item is In progress.", "Фазу ревізії можна вибрати лише тоді, коли елемент «В роботі»."],
  ["Purchased, standard and client-supplied items are always in phase G.", "Купівельні, стандартні та давальницькі вироби — завжди у фазі G."],
  ["The revision phase cannot go back from {from} to {to}.", "Фазу ревізії не можна знизити з {from} до {to}."],
  ["The revision phase can only be chosen when returning the item to In progress, or when uploading a file.", "Фазу ревізії можна вибрати лише під час повернення елемента «В роботу» або під час завантаження файлу."],
  ["The revision counter can only be set by an administrator's correction (1 or more).", "Номер ревізії у фазі може задати лише адміністратор під час коригування (1 або більше)."],
  ["One of the components' status changed in the meantime — refresh and try again.", "Тим часом змінився статус одного з компонентів — оновіть сторінку й спробуйте знову."],
  ["The item's status changed in the meantime — refresh and try again.", "Тим часом змінився статус елемента — оновіть сторінку й спробуйте знову."],
  ["Only parts and assemblies have an owner lock.", "Блокування власником мають лише деталі та збірки."],
  ["Released or cancelled items cannot be locked — they are always unlocked.", "Випущені або скасовані елементи не можна заблокувати — вони завжди розблоковані."],
  ["Released and cancelled items are always unlocked.", "Випущені та скасовані елементи завжди розблоковані."],
  ["The item is not locked.", "Елемент не заблоковано."],
  ["Only the owner can unlock this item.", "Розблокувати цей елемент може лише власник."],
  ["The item's owner changed in the meantime — refresh and try again.", "Тим часом змінився власник елемента — оновіть сторінку й спробуйте знову."],
  ["Only parts and assemblies have a title block.", "Основний напис мають лише деталі та збірки."],

  // Структура / BOM
  ["The structure of this assembly can only be changed while it is In progress — set it back to In progress first.", "Структуру цієї збірки можна змінювати лише в статусі «В роботі» — спершу поверніть її до «В роботі»."],
  ["An item cannot be a child of itself.", "Елемент не може бути дочірнім сам для себе."],
  ["The quantity must be greater than zero.", "Кількість має бути більшою за нуль."],
  ["Cannot add — it would create a cycle in the structure.", "Неможливо додати — це створило б цикл у структурі."],
  ["The position must be a whole number greater than zero.", "Позиція має бути цілим числом, більшим за нуль."],
  ["This position is already taken in this BOM.", "Ця позиція вже зайнята в цій специфікації."],
  ["The new order must contain exactly the same children as the current BOM.", "Новий порядок має містити точно ті самі дочірні елементи, що й поточна специфікація."],
  ["The new order must contain exactly the same roots as the current tree.", "Новий порядок має містити точно ті самі кореневі елементи, що й поточне дерево."],

  // Вкладення та файли
  ["No file in the 'file' field.", "У полі 'file' немає файлу."],
  ["Field 'role' must be 'pdf', 'step', 'cad', 'drawing', 'image' or empty.", "Поле 'role' має бути 'pdf', 'step', 'cad', 'drawing', 'image' або порожнім."],
  ["This item type does not take attachments.", "Цей тип елемента не підтримує вкладень."],
  ["Attachments can only be added while the item is In progress.", "Вкладення можна додавати лише тоді, коли елемент «В роботі»."],
  ["Attachments can only be removed while the item is In progress.", "Вкладення можна видаляти лише тоді, коли елемент «В роботі»."],
  ["Invalid file path.", "Неправильний шлях до файлу."],
  ["The path must be inside the server's file storage.", "Шлях має бути всередині сховища файлів сервера."],
  ["No file exists at the given path.", "За вказаним шляхом файлу немає."],
  ["The file is missing from the server's storage.", "Файл відсутній у сховищі сервера."],
  ["The file does not exist in storage.", "Файл не існує в сховищі."],
  ["No attachments match the selected extensions.", "Жодне вкладення не відповідає вибраним розширенням."],
  ["File type '{ext}' is not accepted. Accepted: {list}.", "Тип файлу «{ext}» не приймається. Дозволено: {list}."],
  ["A {ext} file can be at most {mb} MB.", "Файл {ext} може мати щонайбільше {mb} МБ."],
  ["The upload is larger than the largest allowed file ({mb} MB).", "Завантаження більше за найбільший дозволений файл ({mb} МБ)."],
  ["'{ext}' is not a file extension (letters and digits, e.g. .step).", "«{ext}» не є розширенням файлу (літери й цифри, напр. .step)."],
  ["The limit for {ext} must be between 1 and {mb} MB, or empty for no limit.", "Обмеження для {ext} має бути від 1 до {mb} МБ або порожнім (без обмеження)."],
  ["{ext} is on the list twice.", "{ext} у списку двічі."],

  // CAD-запити, передавання
  ["Field 'ticket' cannot be empty.", "Поле 'ticket' не може бути порожнім."],
  ["Field 'mode' must be 'create' or 'download'.", "Поле 'mode' має бути 'create' або 'download'."],
  ["Field 'runId' cannot be empty.", "Поле 'runId' не може бути порожнім."],
  ["At most {n} components per request.", "Щонайбільше {n} компонентів на запит."],
  ["Field 'kind' must be 'upload' or 'download'.", "Поле 'kind' має бути 'upload' або 'download'."],
  ["Field 'entries' cannot be empty.", "Поле 'entries' не може бути порожнім."],
  ["Every entry needs a non-empty 'key' and 'label'.", "Кожен запис потребує непорожніх 'key' і 'label'."],
  ["Zduplikowany klucz pozycji: '{key}'.", "Дубльований ключ позиції: '{key}'."],
  ["Field 'status' must be 'pending', 'active', 'done', 'failed' or 'skipped'.", "Поле 'status' має бути 'pending', 'active', 'done', 'failed' або 'skipped'."],
  ["Field 'key' cannot be empty.", "Поле 'key' не може бути порожнім."],

  // Клієнти та погодження
  ["The client name cannot be empty.", "Назва R&D відділу не може бути порожньою."],
  ["A client with this name already exists.", "R&D відділ із такою назвою вже існує."],
  ["The client does not exist.", "R&D відділ не існує."],
  ["Name 2 cannot be empty.", "Назва 2 не може бути порожньою."],
  ["This client already has this Name 2.", "Цей R&D відділ уже має таку Назву 2."],
  ["Name 2 does not exist.", "Назва 2 не існує."],
  ["The folder name cannot be empty.", "Назва папки не може бути порожньою."],
  ["Field 'result' must be '{a}', '{b}' or empty.", "Поле 'result' має бути '{a}', '{b}' або порожнім."],
  ["Only parts and assemblies can be verified by the client.", "Погоджувати з R&D відділом можна лише деталі та збірки."],
  ["Client verification is only possible for a Released item.", "Погодження з R&D відділом можливе лише для елемента в статусі «Випущено»."],
  ["This item does not belong to the given project.", "Цей елемент не належить до вказаного проєкту."],

  // Проєкти
  ["The project name cannot be empty.", "Назва проєкту не може бути порожньою."],
  ["A project with this name already exists.", "Проєкт із такою назвою вже існує."],
  ["The given Name 2 does not exist.", "Вказана Назва 2 не існує."],
  ["The given Name 2 does not belong to the selected client.", "Вказана Назва 2 не належить вибраному R&D відділу."],
  ["A project lead cannot be set without a selected client.", "Керівника проєкту не можна вказати без вибраного R&D відділу."],
  ["The given project lead contact does not exist.", "Вказаний контакт керівника проєкту не існує."],
  ["The given contact does not belong to the selected client.", "Вказаний контакт не належить вибраному R&D відділу."],
  ["The given contact belongs to another of this client's Name 2 entries.", "Вказаний контакт належить до іншої Назви 2 цього R&D відділу."],

  // Каталоги
  ["The manufacturer name cannot be empty.", "Назва виробника не може бути порожньою."],
  ["A manufacturer with this name already exists.", "Виробник із такою назвою вже існує."],
  ["The manufacturer does not exist.", "Виробник не існує."],
  ["The product type name cannot be empty.", "Назва типу продукції не може бути порожньою."],
  ["This manufacturer already has a product type with this name.", "Цей виробник уже має тип продукції з такою назвою."],
  ["The subtype name cannot be empty.", "Назва підтипу не може бути порожньою."],
  ["The series/type does not exist.", "Серія/тип не існує."],
  ["This series/type already has a subtype with this name.", "Ця серія/тип уже має підтип із такою назвою."],
  ["The material name cannot be empty.", "Назва матеріалу не може бути порожньою."],
  ["A material with this name already exists.", "Матеріал із такою назвою вже існує."],
  ["A process needs a name in at least one language.", "Операція потребує назви хоча б однією мовою."],
  ["The selected language is not on the documentation language list.", "Вибраної мови немає в списку мов документації."],
  ["The process name cannot be empty.", "Назва операції не може бути порожньою."],
  ["A process must apply to parts, assemblies or both.", "Операція має застосовуватися до деталей, збірок або обох."],
  ["The tag name cannot be empty.", "Назва тегу не може бути порожньою."],
  ["Tags can only be changed while the item is In progress.", "Теги можна змінювати лише тоді, коли елемент «В роботі»."],
  ["Field 'filters' is required.", "Поле 'filters' обов'язкове."],
  ["Invalid notification type.", "Недопустимий тип сповіщення."],

  // Мови документації та підписи
  ["The default documentation language cannot be deleted — choose another one first.", "Мову документації за замовчуванням не можна видалити — спершу виберіть іншу."],
  ["A process has its only name in this language — add a translation for it first.", "Деяка операція має назву лише цією мовою — спершу додайте для неї переклад."],
  ["The language is used in a project — change it in the project properties first.", "Мова використовується в проєкті — спершу змініть її у властивостях проєкту."],
  ["The language name cannot be empty.", "Назва мови не може бути порожньою."],
  ["A language code is 1 to 3 letters A-Z.", "Код мови — від 1 до 3 літер A-Z."],
  ["A language with this name or code already exists.", "Мова з такою назвою або кодом уже існує."],
  ["Unknown label: {key}.", "Невідомий підпис: {key}."],

  // Компанія
  ["The logo can be at most 2 MB.", "Логотип може мати щонайбільше 2 МБ."],
  ["The logo must be a PNG or JPEG file.", "Логотип має бути файлом PNG або JPEG."],

  // Налаштування, сховище, резервні копії
  ["The new path cannot be empty.", "Новий шлях не може бути порожнім."],
  ["The path must be absolute (e.g. /mnt/disk/storage).", "Шлях має бути абсолютним (напр. /mnt/disk/storage)."],
  ["The new path is the same as the current one.", "Новий шлях збігається з поточним."],
  ["Cannot write to the given location: {reason}", "Неможливо записати у вказане розташування: {reason}"],
  ["Choose at least one category to clear.", "Виберіть принаймні одну категорію для очищення."],
  ["Invalid frequency — allowed: 'daily', 'weekly', 'monthly'.", "Недопустима частота — дозволено: 'daily', 'weekly', 'monthly'."],
  ["Frequency 'weekly' requires 'dayOfWeek' in the range 0-6.", "Частота 'weekly' потребує 'dayOfWeek' у діапазоні 0-6."],
  ["Frequency 'monthly' requires 'dayOfMonth' in the range 1-31.", "Частота 'monthly' потребує 'dayOfMonth' у діапазоні 1-31."],
  ["The hour must be in the range 0-23.", "Година має бути в діапазоні 0-23."],
  ["The minute must be in the range 0-59.", "Хвилина має бути в діапазоні 0-59."],
  ["The number of kept copies must be in the range 1-365.", "Кількість копій, що зберігаються, має бути в діапазоні 1-365."],
  ["No backup file in the 'file' field.", "У полі 'file' немає файлу резервної копії."],
  ["The uploaded file is not a valid ZIP archive.", "Завантажений файл не є коректним ZIP-архівом."],
  ["The ZIP has no database.dump — it is not an ePDM backup.", "У ZIP немає database.dump — це не резервна копія ePDM."],
  ["Could not start pg_restore.", "Не вдалося запустити pg_restore."],
  ["Could not start pg_dump.", "Не вдалося запустити pg_dump."],
  ["pg_restore most likely failed (exit code {code}) — the database does not have the expected structure after the restore. File storage was NOT touched.\n{details}", "Імовірно, pg_restore завершився з помилкою (код {code}) — після відновлення база не має очікуваної структури. Сховище файлів НЕ змінено.\n{details}"],
  ["The database and files were restored, but updating the database to this program version failed: {reason}. See the program logs for details.", "Базу й файли відновлено, але оновити базу до цієї версії програми не вдалося: {reason}. Подробиці — в журналах програми."],
  ["A prefix can be at most 4 characters.", "Префікс може мати щонайбільше 4 символи."],
  ["The number of digits must be in the range 0-10.", "Кількість цифр має бути в діапазоні 0-10."],
  ["Give at least one of the fields: 'digits', 'withName'.", "Вкажіть принаймні одне з полів: 'digits', 'withName'."],
  ["The number must be a positive whole number.", "Номер має бути додатним цілим числом."],
  ["Numbering cannot be rewound to {n} -- the database already has an item numbered {m} or higher. Delete it (or choose a lower number) and try again.", "Нумерацію неможливо перемотати до {n} — у базі вже є елемент із номером {m} або більшим. Видаліть його (або виберіть менший номер) і спробуйте знову."],
  ["Invalid date format — expected yyyy-MM-dd.", "Неправильний формат дати — очікується yyyy-MM-dd."],
]

// Англійські слова, які сервер підставляє в повідомлення як значення (назви статусів,
// причини блокування компонентів).
const VALUE_WORDS: Record<string, string> = {
  Released: "Випущено",
  "In review": "На перевірці",
  released: "«Випущено»",
  "at least in review": "щонайменше «На перевірці»",
  w_pracy: "В роботі",
  sprawdzany: "На перевірці",
  wydany: "Випущено",
  anulowana: "Скасовано",
}

const REASON_WORDS: [string, string][] = [
  ["(cancelled)", "(скасовано)"],
  ["(locked by another user)", "(заблоковано іншим користувачем)"],
  ["(in a project you cannot access)", "(у проєкті, до якого ви не маєте доступу)"],
]

type Compiled = { re: RegExp; names: string[]; uk: string }

function escapeRegExp(s: string): string {
  return s.replace(/[.*+?^${}()|[\]\\]/g, "\\$&")
}

const COMPILED: Compiled[] = MESSAGES.map(([en, uk]) => {
  const names: string[] = []
  const source = en
    .split(/(\{[a-zA-Z]+\})/)
    .map((part) => {
      const m = /^\{([a-zA-Z]+)\}$/.exec(part)
      if (!m) return escapeRegExp(part)
      names.push(m[1])
      return "([\\s\\S]*?)"
    })
    .join("")
  return { re: new RegExp(`^${source}$`), names, uk }
})

function translateValue(value: string): string {
  let out = VALUE_WORDS[value] ?? value
  for (const [en, uk] of REASON_WORDS) out = out.replaceAll(en, uk)
  return out
}

export function translateServerMessageUk(message: string): string {
  const text = message.trim()
  for (const { re, names, uk } of COMPILED) {
    const m = re.exec(text)
    if (!m) continue
    return names.reduce((acc, name, i) => acc.replaceAll(`{${name}}`, translateValue(m[i + 1])), uk)
  }
  return message
}
