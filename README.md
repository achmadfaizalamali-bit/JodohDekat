# Jodoh Dekat — GitHub Pages + Google Sheets

## 1. Backend (Google Sheets + Apps Script)
1. Buat Google Sheet baru → Extensions → Apps Script, tempel `Code.gs`. Ganti `SALT` dengan teks acak.
2. Deploy → New deployment → Web app → Execute as **Me**, access **Anyone** → salin URL `/exec`.
3. Setiap kode diubah: Deploy → Manage deployments → Edit → **New version**.
4. Admin: username `icalbwi`, sandi di `ADMIN_PASS`. **Jangan unggah `Code.gs` ke GitHub publik.**

## 2. Frontend (GitHub Pages)
1. Di `index.html`, ganti `GANTI_DENGAN_URL_WEB_APP_APPS_SCRIPT` dengan URL tadi.
2. Unggah **hanya `index.html`** ke repo → Settings → Pages → Deploy from branch.
