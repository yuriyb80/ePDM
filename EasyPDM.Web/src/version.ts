// Версія програми в правому верхньому куті (App.tsx). ePDM: задається під час збирання —
// Dockerfile передає тег релізу як VITE_APP_VERSION (див. .github/workflows/release.yml);
// локальна збірка без нього показує "dev". Сервер повідомляє свою версію окремо
// (GET /api/system/version) — її використовує сторінка «Оновлення».
export const APP_VERSION: string = import.meta.env.VITE_APP_VERSION || "dev"
