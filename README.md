# DHANZIQ — Web Designing & App/Ad Development (Mobile & Laptop)

## Project Structure
- `index.html` — **First Page**: Customer Registration Form (`Name`, `Age`, `Phone Number`, `Address`) connected to the database and Excel sheet (`DHANZIQ_Customers.xlsx`).
- `main.html` — **Second Page (Main Page)**:
  - Top-right navigation with 4 buttons: **Home page**, **Support page**, **Design page**, **About page**.
  - **Home page**: **Shop Web Site**, **Business Web Site**, **Company Web Site**, **Home Business Web Site**, and **Small Business Web Site** buttons with multi-select checklist to send inquiries directly to **`dhanushe311@gmail.com`**.
  - **Support page**: Direct Contact **`+91 8807826067`** and WhatsApp **`+91 8807826067`**.
  - **Design page**: 9 responsive website designs with live **Laptop View** and **Mobile View** preview toggles.
  - **About page**: DHANZIQ Company Owner **Dhanush** and CEO **`********`**.
- `server.ps1` & `start-dhanziq.bat` — Local HTTP server + JSON database (`database/dhanziq_database.json`) + automatic Microsoft Excel generator (`database/DHANZIQ_Customers.xlsx` & `database/DHANZIQ_Customers.csv`).
- `database/schema.sql` — MySQL 8.0 compatible SQL schema (`customers` and `website_inquiries` tables).

## How to Run
1. **Recommended (Auto-saves to `database/DHANZIQ_Customers.xlsx` on disk):**
   Double-click `start-dhanziq.bat` (or run `powershell -NoProfile -ExecutionPolicy Bypass -File server.ps1`).
   It opens `http://localhost:8080/index.html`.
2. **Direct Static Mode:**
   Open `index.html` directly in any browser. It uses IndexedDB in the browser and generates downloadable `.xlsx` Excel sheets natively.
