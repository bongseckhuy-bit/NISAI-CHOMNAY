# ផ្ទះសំណាក់ និស្ស័យប៊ូទិក — Cloud POS (GitHub Pages + Google Sheets)

កញ្ចប់ឯកសារនេះសម្រាប់ដាក់ **Cloud Hosting ២៤/៧ ឥតគិតថ្លៃ** ដោយប្រើ **GitHub Pages** (HTML) ភ្ជាប់ផ្ទាល់ជាមួយ **Google Sheets Apps Script** (Cloud Database + Google Drive Slip Storage)។

## ១. ឯកសារក្នុងកញ្ចប់ Cloud នេះ
- `index.html` — ផ្ទាំង Cloud POS ពេញលេញ (ប្រើលើទូរស័ព្ទ និងកុំព្យូទ័របានគ្រប់ទីកន្លែង)
- `../google-apps-script/Code.gs` — កូដ Google Apps Script Cloud Backend (សម្រាប់ Paste ចូល Google Sheet)

## ២. របៀបដំឡើង Apps Script ក្នុង Google Sheet (៣០ វិនាទី)
1. បើក Google Sheet៖ `https://docs.google.com/spreadsheets/d/1bcSJ4E0GBvFXzONegKorqVhnBan9GpjTBUxAu3C9M5c/edit`
2. ចុច **Extensions → Apps Script**
3. លុបកូដចាស់ទាំងអស់ → ចម្លងកូដពី `google-apps-script/Code.gs` ទៅ Paste ចូល → ចុច **Save (`Ctrl+S`)**
4. ចុច **Deploy → New deployment → Web app**
   - **Execute as:** `Me`
   - **Who has access:** `Anyone`
5. ចុច **Deploy** → **Authorize access** → ចម្លង **Web app URL** (`https://script.google.com/macros/s/.../exec`)

## ៣. របៀបដាក់លើ GitHub Pages
1. ចូល [GitHub](https://github.com) → បង្កើត Repository ថ្មី (ឧ. `nissay-boutique-pos`)
2. Upload ឯកសារ `index.html` នេះចូលក្នុង Repository (កុំ Upload `data/db.json` ព្រោះមាន Bot Token)
3. ចូល **Settings → Pages → Source: Deploy from a branch (`main` / `/root`) → Save**
4. បើកលីង GitHub Pages របស់អ្នក → បិទភ្ជាប់ **Web app URL** ពីជំហានទី ២ រួចចុច **☁️ ភ្ជាប់ Cloud POS** ជាការស្រេច!
