# Amar Zenad — AI Workflow Automation, Python Data Pipelines & Web Portfolio

**Location:** Amman, Jordan (Remote — UTC+3) | **Languages:** Arabic (Native), English (Working Professional)  
**Platforms:** [Fiverr](https://www.fiverr.com/amar_zenad) · [Nafezly](https://nafezly.com/u/amar_zenad) · [Kafiil](https://kafiil.com) · [Baaeed](https://baaeed.com/u/amar_zenad) · [LinkedIn](https://www.linkedin.com/in/amar-zenad-5662b1458/)

---

## Live Interactive Demos

- **WhatsApp AI & n8n Booking Simulator (Interactive):** [https://amarzenad-dot.github.io/amar-zenad-portfolio/08-live-whatsapp-ai-agent/](https://amarzenad-dot.github.io/amar-zenad-portfolio/08-live-whatsapp-ai-agent/)
- **Accounting & Sales Dashboard (Interactive):** [https://amarzenad-dot.github.io/amar-zenad-portfolio/06-live-sales-dashboard/](https://amarzenad-dot.github.io/amar-zenad-portfolio/06-live-sales-dashboard/)
- **PDF Invoice Auditor Simulator (Interactive):** [https://amarzenad-dot.github.io/amar-zenad-portfolio/07-live-invoice-auditor/](https://amarzenad-dot.github.io/amar-zenad-portfolio/07-live-invoice-auditor/)
- **Responsive Arabic Clinic Landing Page:** [https://amarzenad-dot.github.io/amar-zenad-portfolio/05-responsive-clinic-landing-page/](https://amarzenad-dot.github.io/amar-zenad-portfolio/05-responsive-clinic-landing-page/)

---

## Featured Projects

### 1. WhatsApp AI Sales & Support Agent + Google Sheets CRM (`n8n`)
- **Folder:** [`01-n8n-whatsapp-ai-agent/`](./01-n8n-whatsapp-ai-agent/)
- **What it does:** 8-node schema-verified `n8n` workflow receiving WhatsApp Cloud API webhooks, qualifying customer inquiries via an AI agent (intent classification + `hot`/`warm`/`cold` lead scoring), logging structured leads into Google Sheets CRM, sending instant WhatsApp replies, and alerting sales managers on hot leads via Telegram.
- **Stack:** `n8n v1.x`, Webhooks, OpenAI REST API, Google Sheets API, WhatsApp Cloud API, JavaScript Code nodes.

![WhatsApp AI Agent Architecture](./01-n8n-whatsapp-ai-agent/cover_01_en_n8n_whatsapp_ai.png)

---

### 2. Salla / E-Commerce Order Sync & Daily Executive KPI Digest (`n8n`)
- **Folder:** [`02-n8n-salla-sheets-daily-kpi/`](./02-n8n-salla-sheets-daily-kpi/)
- **What it does:** 7-node `n8n` webhook & scheduled reporting pipeline that normalizes store orders, calculates 15% VAT automatically, upserts records into Google Sheets without duplicates, and sends a daily 9:00 AM revenue, VAT, and AOV summary.
- **Stack:** `n8n v1.x`, Store Webhooks (Salla/Zid/Shopify), Schedule Trigger, JavaScript, Google Sheets.

![Store Sync & Daily KPI Digest](./02-n8n-salla-sheets-daily-kpi/cover_02_en_ecommerce_sheets_sync.png)

---

### 3. Automated Invoice & PDF-to-Excel Audit Pipeline (`Python`)
- **Folder:** [`03-python-invoice-pdf-to-excel/`](./03-python-invoice-pdf-to-excel/)
- **What it does:** Python extraction & financial audit pipeline that parses multi-invoice batches, removes duplicate invoice IDs, flags 15% VAT calculation discrepancies automatically, and exports a formatted, formula-driven `.xlsx` workbook with an `Executive_Summary` KPI dashboard.
- **Stack:** `Python`, `openpyxl`, `pdfplumber`, `pymupdf`, `pandas`, `regex`.

![Python Invoice Audit Pipeline](./03-python-invoice-pdf-to-excel/cover_03_en_python_pdf_excel.png)

---

### 4. Automated 4-Sheet Arabic Accounting & Sales Dashboard (`Excel`)
- **Folder:** [`04-excel-accounting-dashboard/`](./04-excel-accounting-dashboard/)
- **What it does:** Dynamic RTL financial workbook (`Executive Dashboard`, `Sales Register` with 15% VAT formulas, `Expenses & Custody` with conditional formatting, and `Payroll` calculator) powered by live `SUMIF`/`COUNTIF` formulas and charts.

![Excel Accounting Dashboard](./04-excel-accounting-dashboard/01_excel_dashboard_preview.png)

---

### 5. Responsive Medical Clinic Landing Page (`HTML5 / CSS3 / JS`)
- **Folder:** [`05-responsive-clinic-landing-page/`](./05-responsive-clinic-landing-page/)
- **What it does:** Fast, lightweight Arabic RTL landing page featuring service cards, pricing packages, and an interactive appointment slot selector linked to a validated booking form.

![Responsive Clinic Landing Page](./05-responsive-clinic-landing-page/03_landing_page_preview.png)
