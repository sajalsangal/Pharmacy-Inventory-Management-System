# 🏥 Pharmacy Management System (Excel + VBA)

A lightweight but powerful **Pharmacy Billing & Inventory Management System**, built in **Excel** using **Tables + VBA Macros**.  
Designed to help small/local pharmacies track daily sales, manage medicine inventory, and maintain vendor records **without needing any expensive software**.

It also includes a completely automated **Analytics Dashboard** which tracks various metrics in real-time and give a comprehensive overview of the store.

---

<img width="1889" height="767" alt="image" src="https://github.com/user-attachments/assets/9e3b28cf-3be2-4916-a3fc-2ffe9a24fbd2" />

<img width="1880" height="793" alt="image" src="https://github.com/user-attachments/assets/aa45694f-1259-483f-86a3-177461c1da76" />



## 📌 Features

### **1. Sales Entry System**
- Entry form row fixed at the top for fast data entry.
- Auto-increment **Sale ID (S.ID)**.
- **Auto-date** if date is left blank.
- Validates mandatory fields (like Medicine Name).
- Automatically updates **Grand Total**.

### **2. Editable Sales Records**
- Update existing sales by entering **S.ID** and clicking **Update**.
- Ensures clean updates without altering other rows.

### **3. Dynamic Dropdowns**
- Medicine list updates automatically when new items are added.
- Vendor list is **dependent** on selected medicine.
- No manual re-validation required.

### **4. Inventory Structure Ready**
- Vendor ↔ Medicine mapping table.
- Batch number, expiry date, purchase price, MRP, and stock fields included for future expansion.

### **5. One-Click Utilities**
| Action | Purpose |
|-------|---------|
| **Enter** | Save new sales entry into records |
| **Clear** | Wipe the entry form (without breaking formulas) |
| **Update** | Modify an existing sale using S.ID |
| **Reset Total** | Reset Grand Total to 0 when required |

---

## 🧠 Technical Architecture

| Component | Description |
|---------|-------------|
| `salesentry` | Input table (1 row) used as entry form |
| `salesdata` | Main table that stores all sales records |
| `vendorsdata` | Mapping table for Medicine ↔ Vendor |
| `salestotal` | Maintains running grand total of all sales |
| VBA Modules | Contains logic for Enter, Clear, Update, and Reset |

The system uses:
- **ListObjects (Excel Tables)** instead of raw ranges — making data reliable & scalable.
- **Memory arrays** to ensure **no partial writes** in case of errors.
- **Error-handled macros** to prevent broken workbook states.

---

## 🔧 Requirements

- **Excel 2016 / 2019 / 2021 / Office 365**
- Macros must be enabled
- File must be saved as **.xlsm (Macro-Enabled Workbook)**

---

## 🚀 How to Use

1. Open the file and enable **Macros**.
2. Enter sale details in the **top entry row**.
3. Click **Enter** to save the sale.
4. To update:
   - Type an existing **S.ID**
   - Modify values
   - Click **Update**.
5. To clear entry form → Click **Clear**
6. To reset the grand total → Click **Reset Total**

---

## 🛠️ Future Enhancements (Planned)

- Complete Purchase Bill entry and stock inward module
- Printable invoice / receipt format

---

## 🤝 Contributions
PRs are welcome!  
If you'd like to add new features or UI improvements, feel free to fork and submit a PR.

---

## 📄 License
This project is open-source under the **MIT License**.

---

## 👤 Author
**Sajal Sangal**  
Data Science + Automation Developer  
