# Topluluk Olayı Planlayıcısı (Community Event Planner)

Excel-based event planning and tracking system with automated monthly summaries, Turkish calendar integration, and VBA auto-sorting functionality.

## 📁 Files

- **Topluluk olayı planlayıcısı1.xlsx** - Original event planner workbook
- **Topluluk olayı planlayıcısı1 - Kopya.xlsx** - Updated copy with corrections on "topla" sheet

## ✨ Features

### Event Tracking
- Log events with dates, roles (HAZIR KITA, GÜLÜŞKÜR, GÖREV), and categories (1B-11B)
- Automatic date-based sorting via VBA macros
- Multiple event types supported

### Calendar View
- Visual calendar display (TAKVİM sheet)
- Automatic month tracking
- Print-optimized version (YAZDIRMA SÜRÜMÜ sheet)

### Monthly Summaries (topla sheet)
- **Automated counting** by event type and day:
  - **HAFTA İÇİ** (Weekdays: Monday-Friday)
  - **CUMARTESİ** (Saturday)
  - **PAZAR** (Sunday)
  - **TOPLAM** (Total)
  - **YÜZDE** (Percentage)

- **Three separate sections:**
  - **HAZIR KITA** (rows 3-13)
  - **GÜLÜŞKÜR** (rows 17-27)
  - **GÖREV** (rows 31-41)

### Administrative Tools
- YÖNETİCİ sheet for management functions
- Month selection with automatic filtering

## 🔧 Technical Details

### Workbook Structure
```
ETKİNLİKLER (Events)    - A1:I39  - Main event tracking table
TAKVİM (Calendar)        - A1:V36  - Calendar view
YAZDIRMA SÜRÜMÜ (Print)  - A1:V36  - Print-optimized calendar
topla (Summary)          - A1:H41  - Monthly summary calculations
YÖNETİCİ (Manager)       - A1:C30  - Administrative functions
```

### Formula Logic

#### Month Selection (topla!H1)
```excel
=MONTH(TAKVİM!$F$3)
```
Hidden cell that drives all monthly filtering.

#### Event Counting Example (HAZIR KITA - Weekdays)
```excel
=SUMPRODUCT((tblEvents[HAZIR KITA]=$B3)*(MONTH(tblEvents[TARİH])=$H$1)*(WEEKDAY(tblEvents[TARİH],2)<=5))
```

**Breakdown:**
- `tblEvents[HAZIR KITA]=$B3` → Match event type (1B, 2B, etc.)
- `MONTH(tblEvents[TARİH])=$H$1` → Filter by selected month
- `WEEKDAY(tblEvents[TARİH],2)<=5` → Weekdays only (Monday=1 to Friday=5)

#### Day Type Variations
- **Weekdays:** `WEEKDAY(tblEvents[TARİH],2)<=5`
- **Saturday:** `WEEKDAY(tblEvents[TARİH],2)=6`
- **Sunday:** `WEEKDAY(tblEvents[TARİH],2)=7`

#### Total Formula
```excel
=C3+D3+E3
```
Sums weekdays, Saturday, and Sunday counts.

#### Percentage Formula (HAZIR KITA - Correct)
```excel
=IF(F3=0,"",F3/SUM($F$3:$F$13))
```
Shows percentage relative to section total, with blank for zero values.

## ⚠️ Known Issues (Kopya Version)

### Critical: Percentage Formula Error

The **GÜLÜŞKÜR** and **GÖREV** sections have **incorrect percentage formulas** that reference the wrong range.

#### Current (WRONG) ❌
```excel
GÜLÜŞKÜR (G17-G27):  =IF(F17=0,"",F17/SUM($F$3:$F$13))
GÖREV (G31-G41):     =IF(F31=0,"",F31/SUM($F$3:$F$13))
```

Both sections incorrectly reference `$F$3:$F$13` (HAZIR KITA's total range).

#### Should Be (CORRECT) ✅
```excel
GÜLÜŞKÜR (G17-G27):  =IF(F17=0,"",F17/SUM($F$17:$F$27))
GÖREV (G31-G41):     =IF(F31=0,"",F31/SUM($F$31:$F$41))
```

Each section should calculate percentages relative to its **own** total range.

### Impact
- GÜLÜŞKÜR percentages show distribution relative to HAZIR KITA totals instead of GÜLÜŞKÜR totals
- GÖREV percentages show distribution relative to HAZIR KITA totals instead of GÖREV totals
- This makes the percentage columns in these sections meaningless/incorrect

### Fix Required
All cells in:
- G17 through G27 (GÜLÜŞKÜR section)
- G31 through G41 (GÖREV section)

Need to have their SUM range corrected.

## 📊 Data Structure

### Events Table (tblEvents)
Located in ETKİNLİKLER sheet with columns:
- TARİH (Date)
- HAZIR KITA (Category 1B-11B)
- GÜLÜŞKÜR (Category 1B-11B)
- GÖREV (Category 1B-11B)
- Additional tracking columns

### Category Values
All three event types use the same 11 categories:
- 1B, 2B, 3B, 4B, 5B, 6B, 7B, 8B, 9B, 10B, 11B

## 🚀 Usage

1. **Log Events:** Enter event data in ETKİNLİKLER sheet
2. **Select Month:** Choose month in TAKVİM!F2 (automatically updates topla sheet via TAKVİM!F3)
3. **View Summary:** Check topla sheet for monthly breakdown by event type and day
4. **Print Calendar:** Use YAZDIRMA SÜRÜMÜ sheet for printing

## 🔍 Formula Analysis Notes

### ArrayFormula Objects
The GÜLÜŞKÜR and GÖREV sections (columns C-E) display as ArrayFormula objects when read programmatically. These are likely dynamic array formulas similar to HAZIR KITA's SUMPRODUCT formulas but entered as array formulas.

### VBA Macros
The workbook contains VBA macros for auto-sorting functionality. These require macros to be enabled when opening the file.

## 📝 Version History

- **Original (Topluluk olayı planlayıcısı1.xlsx)** - Initial version
- **Kopya (Topluluk olayı planlayıcısı1 - Kopya.xlsx)** - Updated version with corrections to topla sheet (but percentage formulas still need fixing)

## 🛠️ Next Steps

1. Fix percentage formulas in GÜLÜŞKÜR section (G17-G27)
2. Fix percentage formulas in GÖREV section (G31-G41)
3. Verify all array formulas in columns C-E for both sections
4. Test with sample data to ensure correct percentage calculations

---

**Last Updated:** November 2025  
**File Format:** Excel Workbook (.xlsx) with VBA macros  
**Language:** Turkish (Türkçe)