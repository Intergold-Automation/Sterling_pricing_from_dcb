# 💎 Sterling Pricing From DCB

**Live App:** [sterling-pricing-from-dcb.streamlit.app](https://sterling-pricing-from-dcb.streamlit.app/)

---

## 📌 Overall Purpose

The **EST Pricing Sheet Generator** is a web tool built with Python and Streamlit that automates jewelry sample pricing sheet preparation.

Instead of manually copying style numbers, product photos, diamond details, metal weights, findings, and remarks from a shipment sheet into a pricing workbook—and manually fixing broken Excel formulas—this app does the entire process automatically in seconds.

You upload the **Sample Shipment RM Details** file (**File A**), and the app produces a ready-to-use, fully formatted **EST Pricing** workbook (**File B**) with all formulas, subtotals, images, and summary lookups intact.

---

## 🔄 Flow of Information

```text
[File A: Sample Shipment .xlsx]
              │
              ▼
┌───────────────────────────────────────────┐
│ 1. Load Reference Files                   │
│    • RM_MST_CODE_SHORTLISTED.xlsx (Metals)│
│    • Est. Pricing Template (File B)       │
└───────────────────────────────────────────┘
              │
              ▼
┌───────────────────────────────────────────┐
│ 2. Parse File A (pricing_generator.py)    │
│    • Detect each style via "Cust" column  │
│    • Extract Style No, Image & Remarks    │
│    • Read Diamond rows (Cols F–K)         │
│    • Split Metals vs. Findings (Col G)    │
└───────────────────────────────────────────┘
              │
              ▼
┌───────────────────────────────────────────┐
│ 3. Build Pricing Tabs (SSP & MSP)         │
│    • Clone template styling & borders     │
│    • Expand block height if > 10 rows     │
│    • Anchor product images in Column A    │
│    • Shift Excel formulas & SUM ranges    │
└───────────────────────────────────────────┘
              │
              ▼
┌───────────────────────────────────────────┐
│ 4. Sync Summary Tab                       │
│    • Generate one row per style           │
│    • Embed style thumbnail images         │
│    • Update VLOOKUP bounds to match rows  │
└───────────────────────────────────────────┘
              │
              ▼
┌───────────────────────────────────────────┐
│ 5. Web Preview, QA Checks & Download      │
│    • Flag missing images/metals/diamonds  │
│    • Search & filter styles in browser    │
│    • Download EST_Pricing_Output_*.xlsx   │
└───────────────────────────────────────────┘

```

### Step-by-Step Breakdown

1. **Upload & Reference Check (`app.py`)**
* The app verifies that the two required reference files (`Est. Pricing for samples - 21.10.26.xlsx` and `RM_MST_CODE_SHORTLISTED.xlsx`) exist in the project folder.


* The user uploads **File A** (`.xlsx`) through the Streamlit web interface.




2. **Extract Style Blocks (`parse_shipment_file`)**
* Reads valid metal codes from **Column C** of `RM_MST_CODE_SHORTLISTED.xlsx`.


* Scans **File A** starting from Row 7 and identifies where each jewelry style starts using non-empty entries in the `Cust` column.


* For every style block, extracts:
* **Style No** (Column A) and **Product Image** (anchored in Column B)


* **Diamond Details** (Columns F to K)


* **Metals & Findings** (Column G codes and Column K weights)—automatically classified as a **Metal** if the code exists in the RM Master list, or as a **Finding** otherwise


* **Remarks** (Column M)






3. **Populate `SSP` and `MSP` Sheets (`_populate_pricing_tab`)**
* Captures the formatting, fonts, borders, and formulas of a standard style block (Rows 7–16), subtotal row (Row 17), and blank spacer row (Row 18) from the template.


* Creates a block of **at least 10 rows** per style, automatically expanding the block if a style has more than 10 diamond, metal, or finding rows.


* Places the Style No and anchors the product image in **Column A**.


* Fills in diamond rows, metal rows, finding rows (Column V in `SSP`, Column W in `MSP`), and remarks (Column AJ in `SSP`).


* Dynamically shifts all relative Excel formulas (`SUM`, `VLOOKUP`, weight/value formulas) to match the new row numbers while keeping `$`-locked cells and `Dia Grid` sheet references unchanged.


* Updates Row 4 grand totals at the top of each tab to cover all generated styles.




4. **Update `Summary` Sheet (`_update_summary_tab`)**
* Creates one summary row per style starting at Row 5, embeds each style's image, and updates `VLOOKUP` table ranges (`SSP!$A$7:...` and `MSP!$A$7:...`) so every formula points to the exact end row of the generated sheets.




5. **Preview, QA Checks & Download (`app.py`)**
* Displays high-level summary metrics (**Total Styles**, **Total Diamond Weight**, **Total Metal Weight**, **Expanded Blocks**, and **QA Alerts**).


* Runs automatic quality checks on every style and flags potential issues (`Missing Image`, `No Metal`, `No Diamonds`, `No Remark`).


* Allows searching by Style No, Metal, Finding, or Remark and filtering by QA Alerts or Expanded Blocks before downloading the final `.xlsx` file.





---

## ✨ Key Features

* **Zero Manual Formula Fixing:** Automatically adjusts row offsets in `SUM` and `VLOOKUP` formulas across `SSP`, `MSP`, and `Summary` tabs.


* **Dynamic Row Expansion:** Handles styles with more than 10 diamond or metal/finding rows without overwriting adjacent blocks.


* **Automatic Metal vs. Finding Sorting:** Uses the RM Master reference list to separate precious metals from findings accurately.


* **Built-in QA Dashboard:** Highlights incomplete style blocks (such as missing images or missing remarks) right on screen before you download the file.


* **Fast Caching with Session State:** Processes the uploaded Excel file once and lets you search or filter the preview table instantly without re-running the generator.



---

## 📁 Project Structure

```text
├── app.py                                  # Streamlit web UI, QA checks, search/filters & download
├── pricing_generator.py                    # Core Excel parsing, formula shifting & workbook builder
├── Est. Pricing for samples - 21.10.26.xlsx # Master File B template (SSP, MSP, Summary, Dia Grid)
├── RM_MST_CODE_SHORTLISTED.xlsx            # Reference list of valid metal RM codes (Column C)
└── requirements.txt                        # Python package dependencies

```



---

## 📋 Expected Input Format (File A)

For accurate extraction, **File A** (`.xlsx`) should follow this layout:

* **Row 5:** Column headers (including `Style No` and `Cust`)


* **Row 7 onward:** Style data blocks, where each new style begins on a row with a non-empty **Cust** cell (Column C)


* **Column A:** Style Number


* **Column B:** Embedded product image


* **Columns F–K:** Diamond breakdown rows (contiguous rows starting from the style's first row)


* **Column G & Column K:** Metal and Finding codes (Col G) and weights (Col K) listed below the diamond rows


* **Column M:** Style remarks



---

## 🛠️ Run Locally

1. **Clone the repository**
```bash
git clone <your-repo-url>
cd <your-repo-folder>

```


2. **Install dependencies**
```bash
pip install -r requirements.txt

```


*(Installs `streamlit`, `openpyxl`, `pandas`, and `Pillow`)*


3. **Ensure reference files are in the root folder**
* `Est. Pricing for samples - 21.10.26.xlsx`


* `RM_MST_CODE_SHORTLISTED.xlsx`




4. **Start the Streamlit app**
```bash
streamlit run app.py

```





---

## ⚠️ QA Alerts Reference

| Alert Label | Meaning |
| --- | --- |
| `✅ OK` | Style has an image, metal, diamond rows, and remark|
| `Missing Image` | No embedded image was found in Column B for this style block|
| `No Metal` | None of the Column G codes matched `RM_MST_CODE_SHORTLISTED.xlsx`|
| `No Diamonds` | No diamond rows were found in Columns F–K|
| `No Remark` | Column M was empty across all rows of this style block|