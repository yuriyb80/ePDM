// Версія програми в правому верхньому куті (App.tsx). ePDM: задається під час збирання —
// Dockerfile передає тег релізу як VITE_APP_VERSION (див. .github/workflows/release.yml);
// локальна збірка без нього показує "dev". Сервер повідомляє свою версію окремо
// (GET /api/system/version). З v1.0.1 оновлення — лише через SSH (сторінки «Оновлення» немає).
export const APP_VERSION: string = import.meta.env.VITE_APP_VERSION || "dev"
