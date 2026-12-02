BEGIN;

-- ePDM: прибрано польську та німецьку. Мови документації: English і Українська.
-- Українську додаємо; PL/DE видаляємо лише тоді, коли жоден проєкт на них не посилається
-- (головна мова або список мов проєкту) і вони не є мовою за замовчуванням — інакше лишаються,
-- і адміністратор прибирає їх сам у Налаштування -> Мова після перепризначення проєктів.
-- Разом із мовою (ON DELETE CASCADE) зникають її підписи документів і переклади технологічних
-- операцій цією мовою.
INSERT INTO project_languages (name, code) VALUES ('Українська', 'UK')
ON CONFLICT DO NOTHING;

DELETE FROM project_languages l
WHERE l.code IN ('PL', 'DE')
  AND NOT l.is_default
  AND NOT EXISTS (SELECT 1 FROM projects p WHERE p.main_language_id = l.id)
  AND NOT EXISTS (SELECT 1 FROM project_language_links k WHERE k.language_id = l.id);

COMMIT;
