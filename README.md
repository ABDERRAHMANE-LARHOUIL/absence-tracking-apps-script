<div align="center">

# 📋 Automated Absence Tracking: Google Sheets → Forms → Power BI

**A small but complete BI chain built during my internship at the LERMA laboratory: an Apps Script that generates and maintains the attendance form from the timetable, then feeds a Power BI dashboard.**

[![Google Apps Script](https://img.shields.io/badge/Google%20Apps%20Script-4285F4?logo=google&logoColor=white)](https://developers.google.com/apps-script)
[![Google Forms](https://img.shields.io/badge/Google%20Forms-7248B9?logo=googleforms&logoColor=white)](https://www.google.com/forms/about/)
[![Power BI](https://img.shields.io/badge/Power%20BI-F2C811?logo=powerbi&logoColor=black)](https://powerbi.microsoft.com/)
[![JavaScript](https://img.shields.io/badge/JavaScript-F7DF1E?logo=javascript&logoColor=black)](apps-script/Code.gs)

</div>

---

## 🏗️ Architecture

```mermaid
flowchart LR
    A[Google Sheet<br/>timetables S1/S3/S5<br/>student lists] -->|Apps Script<br/>createAbsenceForm| B[Google Form<br/>Suivi Absences]
    B -->|onFormSubmit trigger| C[Responses sheet<br/>cleaned & normalised]
    C -->|ETL| D[Power BI dashboard<br/>KPIs, trends, alerts]
```

## ✨ What the script does

- 🧾 **Builds the form automatically** from the spreadsheet: semesters, courses, teachers, time slots and student lists, so nobody maintains dropdowns by hand
- 🔁 **One-click refresh** from a custom *Gestion Absences* menu in Google Sheets
- ✅ **Data validation** before generation: deduplication, label sanitising, Forms size limits (lists capped, long labels trimmed)
- 🛟 **Graceful fallbacks**: switches to free-text questions when a list would exceed the Forms limits
- ⚡ **Submission trigger** (`onFormSubmit`) that normalises each answer into a clean responses sheet, ready for Power BI
- 💬 **User feedback**: success dialog with the form link, readable error messages

## 📊 Dashboard

The Power BI report (KPIs: absence rate, evolution over time, breakdown by course and semester, alerts above thresholds) is **not published here** because it contains real attendance data.

## 🚀 Use it

1. Create a Google Sheet with the tabs `Programme S1/S3/S5` and `Etudiants S1/S3/S5`
2. *Extensions → Apps Script*, paste [`apps-script/Code.gs`](apps-script/Code.gs), save
3. Reload the sheet and use **Gestion Absences → Créer / Mettre à jour le formulaire**
4. Connect Power BI to the responses sheet

## 👤 Author

**Abderrahmane Larhouil**, Business Intelligence intern, LERMA laboratory, Rabat (2025).
