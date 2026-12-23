# Excel VBA Mini-ERP & Pre-Accounting System (Prototype)

A lightweight, multi-module Mini-ERP and pre-accounting prototype built with **Microsoft Excel & VBA**. Designed to simulate core commercial workflows—inventory management, customer/supplier accounts (Cari), receivables/payables tracking, invoicing, and dynamic multi-criteria reporting—without requiring an external database server.

> **Note:** This project is a working prototype/MVP built to practice ERP business logic, relational table design within Excel, and VBA UserForm automation.

---

## Key Features

* **Master Data Management:** Dedicated tables for Inventory Cards (`Stok Kartları`) and Customer/Supplier Cards (`Cari Kartlar`) with grouping, sub-grouping, and custom code fields (Custom Code 1–3).
* **Account Ledger & Receivables/Payables Tracking (`Cari Hareketler`):** Tracks all debit (borç) and credit (alacak) transactions—including sales, collections, and payments by cash, card, or check—to calculate real-time customer/supplier balances.
* **Automated Document Numbering:** Parameter-driven sequential ID generation (`PARAMETRELER` sheet) for Stock (`STK`), Account (`CAR`), Transactions (`SH`, `CH`), and Sales/Purchase Invoices (`SF`, `AF`).
* **Invoicing Module (`Fatura Modülü`):** Supports both Sales and Purchase invoices with automatic subtotal, VAT (KDV inclusive/exclusive), and grand total calculations, updating inventory and account ledgers.
* **Interactive VBA UserForms:** Custom search and data-entry interfaces (`Frm_StokBul`, `Frm_CariBul`, `Frm_Tarih`, `StokHareket`, `CariHareket`) to speed up record lookup and prevent manual entry errors.
* **Dynamic Reporting Suite (6 Reports):**
  * Stock & Inventory Movement Reports (`Stok_Raporla`, `Stok_Hareket_Raporu`)
  * Account Balance & Ledger Reports (`Cari_Raporla`, `Cari_Hareket_Raporu`)
  * Invoice & Line-Item Reports (`Dinamik_Fatura_Raporu`, `Fatura_Hareket_Raporu`)
  * Filterable by date range, category/sub-category, custom codes, city/district, and min/max balance or stock levels.

---

## Repository Structure

```text
excel-vba-mini-erp/
├── TicariProgram.xlsm    # Main macro-enabled Excel workbook
├── src/                  # Exported VBA source code (.bas, .frm, .cls) for easy code review
└── README.md


How to Run
Download TicariProgram.xlsm.

Open the file in Microsoft Excel (Windows desktop version recommended).

Click Enable Content when prompted to allow macros.

Navigate through the modules starting from the Ana Sayfa (Home) sheet.

(To inspect the VBA code without opening Excel, browse the exported modules inside the src/ directory.)

Known Limitations & Future Improvements
Prototype Status: Built as a learning and proof-of-concept project; edge-case validations and error handling can be further hardened.

Scalability: Currently stores records in Excel worksheets; migrating the backend storage to SQLite / Firebird / MS SQL Server via ADO would support larger datasets and multi-user access.

UI Localization: Worksheet labels and form captions are currently in Turkish.
