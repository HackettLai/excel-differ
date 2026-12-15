# Excel Differ 📊

A web-based Excel file comparison tool that helps you identify differences between two Excel files quickly and easily. Runs completely in your browser with no server uploads required.

![Excel Differ](https://img.shields.io/badge/version-2.3.2-blue.svg)
![License](https://img.shields.io/badge/license-MIT-green.svg)
![Static Badge](https://img.shields.io/badge/AI%20Assist-Claude%20Sonnet%204.5-orange)
![Static Badge](https://img.shields.io/badge/AI%20Assist-Muse%20Wonder-orange)

| Upload Interface | Sheet Selection | Unified Diff View |
| :--------------: | :-------------: | :---------------: |
| <img width="600" alt="Drag and drop Excel files to upload" src="https://upload.hackettlai.com/default/2026/s1-1768564290238.jpg" /> | <img width="600" alt="Select sheets from dropdown menus" src="https://upload.hackettlai.com/default/2026/s2-1768564290242.jpg" /> | <img width="600" alt="View differences in unified table with color-coded changes" src="https://upload.hackettlai.com/default/2026/s3-1768564290245.jpg" /> |

## Features ✨

- **📁 Drag & Drop Support** - Simply drag and drop Excel files to compare
- **📄 CSV File Support** - Supports CSV files with UTF-8 encoding (one-time session warning) ⭐ NEW
- **🔍 Unified Table View** - View differences in a single unified table with old/new row indices
- **📍 Position-based Comparison** - Option to match rows strictly by position without requiring a key column ⭐ NEW
- **🎯 Custom Header Row Selection** - Choose which row contains headers (default: Row 1)
- **🔑 Key Column Selection** - Select which column to use for row matching
- **🤖 Auto-Detect Common Columns** - Automatically finds matching columns between files
- **🎯 Smart Column Matching** - Intelligently matches columns by header content, not position
- **🧩 Merged Cell Support** - Merged ranges read the way Excel displays them: the value fills the whole range
- **📐 Fitted Column Widths** - Columns fit their content (max 400px) and stretch evenly to fill the window
- **📊 Cell-Level Diff** - Highlights individual cell changes with old → new value display
- **🔄 Column Reordering Handling** - Correctly matches columns even when reordered
- **🎯 Change Navigation** - Jump between changes with Previous/Next buttons or the Left/Right arrow keys
- **🖱️ Click-to-Navigate** - Click any changed cell to jump to that change
- **📍 Visual Change Counter** - Track your position through changes (e.g., "5 / 23")
- **💡 Visual Indicators** - Color-coded cells for easy identification of changes
- **🔒 100% Local** - All processing happens in your browser, no data leaves your device
- **🚀 No Server Required** - Runs entirely client-side

## Demo 🎬

[Live Demo](https://excel-differ.hackettlai.com)

## What's New in Version 2.3.2 🎉

### Major Enhancements

- **Source File Names in the Comparison View**: ⭐ NEW  
  The Sheet Comparison view now shows the actual file name under each "📁 File A:" / "📁 File B:" label (long names are truncated with an ellipsis and shown in full on hover), so the comparison direction stays visible after leaving the upload screen and the two files cannot be mixed up.

### Bug Fixes & Improvements

- ✅ Fixed CSV files silently failing to load: selecting a CSV first showed a blocking encoding-notice dialog, and if that dialog dismissed itself the selection was swallowed and the file never loaded. CSVs now load immediately, like Excel files
- ✅ Fixed being unable to re-select the same file after removing it or after a cancelled selection: the file input is now reset after every selection
- ✅ Fixed the file picker occasionally being triggered twice by a single click on an upload box

## What's New in Version 2.3.1 🎉

### Major Enhancements

- **One-Sided Sheet View**: ⭐ NEW  
  A sheet that exists in only one of the two files is now badged "(only in File A)" / "(only in File B)" in the sheet dropdown. Selecting it shows the sheet on its own, with every row marked as deleted (File A only) or added (File B only) and a banner explaining the view, instead of silently pairing it with an unrelated sheet from the other file.

### Bug Fixes & Improvements

- ✅ Fixed the "Show all rows" filter marking every row as changed when a whole column was added or deleted: a matched row now counts as changed only when a cell in a column present in both files changed (the added/deleted column is still marked in the header)
- ✅ Fixed column widths staying at their old size when the browser window was resized: the leftover-space distribution now re-runs on resize
- ✅ Fixed added/deleted rows occasionally borrowing another row's modified-cell highlight when their row numbers coincided
- ✅ Comparing two different sheet names (both present in both files) now shows a warning banner above the table, so the pairing is never mistaken for a same-sheet comparison

## What's New in Version 2.3.0 🎉

### Major Enhancements

- **Merged Cell Support**: ⭐ NEW  
  Merged ranges now read the way Excel displays them: a merged range's value fills the whole range, so merged headers, vertically merged item numbers and session blocks spanning rows all compare correctly. Previously every continuation cell of a merged range read as blank.

- **Blank Column Detection**: ⭐ NEW  
  A blank column inserted between data columns now appears in the diff as an added/deleted column, rendered narrow (the column letter identifies it). Only blank columns at the sheet edges are trimmed.

- **Row-Based Change Navigation**:  
  The Left/Right arrow keys (and Previous/Next buttons) now jump by changed row, and the counter counts rows. Hold Shift to jump cell by cell. Added/deleted rows land on their first non-empty cell.

### Bug Fixes & Improvements

- ✅ Fixed key column mapping when a blank or merged header sits before it (the selected column could silently map to its neighbour)
- ✅ Fixed duplicate header names silently dropping a column from the comparison: repeats are now distinguished as "Name", "Name (2)", ...
- ✅ Fixed deleted rows being anchored to the wrong position when rows were reordered
- ✅ Fixed key column matching when the key column sits at different positions in the two files (e.g. Email Address in column G of one file and column H of the other)
- ✅ Fixed arrow-key navigation ignoring key presses while the "Show all rows" toggle had keyboard focus
- ✅ Fixed modified-cell highlighting being missed when a matched row moved position
- ✅ Faster large-sheet rendering: changed rows only by default, with a "Show all rows" toggle switch
- ✅ Smoother cell tooltips in Safari (positioned once per cell, no mouse tracking)
- ✅ Column widths now fit each column's content (capped at 400px); when the table is narrower than the window, the leftover space is shared equally between the columns
- ✅ Blank columns are slightly wider, so the "Blank" placeholder stays on one line
- ✅ Fixed duplicate key values silently dropping rows: when the key column contains repeats, rows now pair up in order of appearance (1st with 1st, 2nd with 2nd, ...) and any extra occurrences are shown as added/deleted rows instead of vanishing
- ✅ Fixed the first Left-arrow press skipping the last changed row: from no selection it now lands on the final change, matching how Right wraps to the first
- ✅ Fixed column matching when a header changed only in letter case ("Email Address" vs "email address"): the column's cells are now compared and highlighted instead of being silently skipped

## Version 2.2.1 🎉

### Major Enhancements

- **Interleaved Row Sorting**: ⭐ NEW  
  Deleted rows now appear in context! When rows are deleted, they're inserted immediately before the next corresponding new row position, making it much easier to understand what changed and where.
  
  **Example:**

  - Old File: New File:
  - Row 5: Data A Row 5: Data B
  - Row 6: Data B Row 6: Data C
  - Row 7: Data C

  - Display Order (Interleaved):
  - Row 5 → 5: Data A → Data B (Modified)
  - Row 6 → -: Data B (Deleted, shown before new row 6)
  - Row 7 → 6: Data C (Matched)
- **Blank Key Column Handling**: ⭐ NEW  
When rows have empty key column values, the tool now intelligently matches them using:
  1. Position-based matching (same row number in both files)
  2. Content comparison (all columns must match exactly)

  This prevents false positives when comparing files with occasional blank IDs.

- **Enhanced Row Matching Accuracy**: ⭐ NEW  
  - Fixed row number calculation for non-default header rows
  - Improved Excel row number display (correctly shows header row + data row index)
  - Better handling of edge cases in key-based matching

### Bug Fixes & Improvements

- ✅ Fixed row sorting to show deleted rows in logical positions
- ✅ Corrected Excel row number calculation for all header row selections
- ✅ Improved blank key column matching logic
- ✅ Fixed row type detection (matched/added/deleted)
- ✅ Enhanced debug logging for troubleshooting
- ✅ Improved CSV warning UX - now shows only once per browser session


## Supported File Formats 📋

- `.xlsx` - Excel 2007+ files
- `.xls` - Excel 97-2003 files
- `.csv` - Comma-separated values files (UTF-8 encoding recommended) ⭐ NEW

**File Size:** No hard limit is enforced. Files are processed entirely in your browser, so the practical limit is browser memory; keep files under ~50MB as a guide

**CSV File Notes:** ⭐ NEW
- ✅ CSV files must be saved in UTF-8 encoding
- ⚠️ A one-time warning will appear when uploading CSV files
- 💡 If you see garbled Chinese characters, re-save your CSV as UTF-8 in Excel or Notepad++
- 🔄 Warning only shows once per browser session (cleared on page refresh)

## Getting Started 🚀

### Prerequisites

No installation required! Just a modern web browser:

- Chrome (recommended)
- Firefox
- Safari
- Edge

### Installation

1. Clone the repository:

```bash
git clone https://github.com/HackettLai/excel-differ.git
cd excel-differ
```

2. Open `index.html` in your web browser:

```bash
# On macOS
open index.html

# On Linux
xdg-open index.html

# On Windows
start index.html
```

That's it! No build process or dependencies to install.

## Usage 📖

### Basic Workflow

1. **Upload Files**

   - Click "Select File" or drag & drop your Excel files into the upload areas
   - File A: Original/older version
   - File B: New/updated version

2. **Start Comparison**

   - Click the "Start Comparing" button
   - Wait for files to be parsed and compared

3. **Configure Comparison Settings**
   
   a. **Select Header Rows** (default: Row 1)
      - Choose which row contains column headers for File A
      - Choose which row contains column headers for File B
      - Supports rows 1-50
   
   b. **Select Key Column** (auto-detected)
      - Tool automatically detects common columns between files
      - Select which column to use for matching rows
      - Example: "Employee ID", "Order Number", "Product Code"
      - ⚠️ If no common columns found, you may need to add one manually
   
   c. **Click "Compare"** to view differences

4. **Review Differences**

   - View all changes in a unified table
   - See old/new row indices for each row
   - Modified cells show "old value → new value"
   - Added columns marked with green header (+B)
   - Deleted columns marked with red header (−D)

5. **Navigate Changes**
   - Click "Previous" or "Next" buttons to jump between changes
   - Use keyboard shortcuts: `←` for previous changed row, `→` for next changed row (hold Shift to jump cell by cell)
   - Click directly on any changed cell to navigate to it
   - Track your position with the change counter (e.g., "5 / 23")

### Understanding the Results

#### Column Headers (Two Rows)

- **Row 1**: Column letters with indicators
  - Normal columns: `A`, `B`, `C`
  - Added columns: `+B` (green background)
  - Deleted columns: `−D` (red background)
- **Row 2**: Header content
  - Shows actual header text from Excel
  - Blank columns show an empty name cell and render narrow; the column letter in Row 1 identifies them

#### Row Indices

- **Old Column**: Row number in File A (or `-` if row was added)
- **New Column**: Row number in File B (or `-` if row was deleted)

#### Cell Highlighting

- 🟢 **Green Background** - Cell in added column or added row
- 🔴 **Red Background** - Cell in deleted column or deleted row
- 🟡 **Yellow Background** - Cell value was modified (shows old → new)
- ⚪ **White Background** - Unchanged cell

#### Cell Content Display

- **Modified cells**: `old value → new value`
- **Empty cells**: Shown as `Blank` in italic gray text
- **Normal cells**: Display current value

## Project Structure 📁

```
excel-differ/
├── index.html              # Main HTML file
├── styles.css              # Styling and layout
├── js/
│   ├── main.js            # Application entry point and controller
│   ├── fileHandler.js     # File upload, drag-and-drop, validation
│   ├── excelParser.js     # Excel parsing using SheetJS
│   ├── diffEngine.js      # Core comparison algorithm
│   ├── diffViewer.js      # Unified table renderer and navigation
│   └── copyright.js       # Copyright year management
└── README.md              # This file
```

## Technologies Used 🛠️

- **Pure JavaScript (ES6+)** - No frameworks, vanilla JS with modules
- **[SheetJS (xlsx)](https://sheetjs.com/)** - Excel file parsing
- **HTML5** - Modern web standards
- **CSS3** - Styling, animations, and responsive design
- **File API** - Browser-native file handling
- **Keyboard API** - Keyboard shortcut support

## Browser Compatibility 🌐

| Browser | Version | Status             |
| ------- | ------- | ------------------ |
| Chrome  | 90+     | ✅ Fully Supported |
| Firefox | 88+     | ✅ Fully Supported |
| Safari  | 14+     | ✅ Fully Supported |
| Edge    | 90+     | ✅ Fully Supported |

## Features in Detail 🔬
### Interleaved Row Sorting
**Problem:** Traditional diff tools show all deletions at the top or bottom, making it hard to understand context.

**Solution:** Excel Differ uses intelligent interleaved sorting:
1. **Matched and Added Rows:** Follow new file's order
2. **Deleted Rows:** Inserted before the next new row that corresponds to a later old row position

**Algorithm:**
- Matched and added rows are ordered by their position in the new file
- Each deleted row is placed immediately before the next surviving row that followed it in the old file (or after the last surviving row before it, if none follows)

**Example:**
```
Old File:              New File:
Row 5: Product A       Row 5: Product B
Row 6: Product B       Row 6: Product C
Row 7: Product C       Row 7: Product D
Row 8: Product D

If "Product A" is deleted:

Display Order:
5 → -:  Product A      (Deleted, shown before row 5)
6 → 5:  Product B      (Matched)
7 → 6:  Product C      (Matched)
8 → 7:  Product D      (Matched)
```

This creates a natural reading flow where deletions appear exactly where they belong contextually.


### Smart Column Matching

The tool matches columns by header content, not position:

- **Header-Based Matching**: Columns with identical header text are matched
  - Example: If "Email Address" moves from column G to H, it's still matched correctly
- **Case-Insensitive Matching:** "Email" matches "email", "EMAIL", etc.
- **Reordering Tolerance**: Column position changes don't trigger false positives
  - Cells are compared based on what column they logically belong to
  - Reordered columns are NOT marked as added/deleted
- **True Add/Delete Detection**: Only reports genuine column additions/deletions
  - Added column: Header exists in File B but not in File A
  - Deleted column: Header exists in File A but not in File B

### Blank Key Column Handling
**Challenge:** What happens when key column values are blank?

**Solution:** Multi-step intelligent matching:

1. **Non-blank keys:** Match by key value (normal behavior)
2. **Blank keys in old file:**
    - Check if same position exists in new file with blank key
    - Compare all column values for exact match
    - If match: Treat as same row (matched)
    - If no match: Treat as separate rows (deleted + added)

**Example:**
```
File A:                File B:
Row  | ID | Name       Row  | ID | Name
  5  |    | Alice        5  |    | Alice   ← Matched (blank ID + content match)
  6  |    | Bob          6  |    | Charlie ← No match (different content)
  
Result:
Row 5 → 5:  Alice      (Matched - blank ID but content identical)
Row 6 → -:  Bob        (Deleted)
Row - → 6:  Charlie    (Added)
```
This prevents treating identical blank-ID rows as different.

### Row Matching Modes
**Key-Based Matching (Recommended)**
Uses a user-selected Key Column for matching:
- **Select Key Column:** Choose any column that exists in both files
- **Auto-Detection:** Tool finds common columns automatically
- **Case-Insensitive Column Names:** "Email" matches "email" when matching columns (key values themselves are matched exactly)
- **Duplicate Keys:** If the key column contains repeats, occurrences pair up in order of appearance (1st with 1st, 2nd with 2nd, ...); extra occurrences show as added/deleted rows
- **Blank Key Handling:** Uses position + content matching for blank keys

**Example:**
```
If "Employee ID" is selected as key:

File A:                File B:
Row | ID   | Name      Row | ID   | Name
 10 | 1001 | Alice      10 | 1001 | Alice   ← Matched by ID
 11 | 1002 | Bob        11 | 1003 | Charlie ← Different IDs = different rows
 12 | 1003 | Charlie    12 | 1002 | Bob     ← Matched by ID (reordered)

Result:
10 → 10: Alice         (Matched)
11 → -:  Bob (ID 1002) (Deleted)
12 → 12: Bob (ID 1002) (Matched, reordered)
-  → 11: Charlie       (Added)
```

**Position-Based Matching**
Select "(Use Row Position)" to match rows strictly by position:

- **No Key Required:** Works without unique identifiers
- **Simple Comparison:** Row N in File A matches Row N in File B
- **Best For:** Simple datasets, fixed-structure reports

**Example:**
```
File A:                File B:
Row 5: Alice          Row 5: Bob     ← Position 5 = Modified
Row 6: Bob            Row 6: Bob     ← Position 6 = Unchanged

Result:
5 → 5: Alice → Bob    (Modified)
6 → 6: Bob            (Unchanged)
```


### Change Navigation

Quickly navigate through all changed rows (hold Shift to move cell by cell):

- **Previous/Next Buttons** - Navigate sequentially through changes
- **Keyboard Shortcuts** - Press `←` / `→` for previous / next changed row, Shift + arrows for cells
  - Only active when not typing in input fields
  - Works globally across the page
- **Click Navigation** - Click any changed cell to jump to that change
  - Updates current position in navigation sequence
  - Automatically scrolls cell into view
- **Change Counter** - Shows current position and total changes (e.g., "5 / 23")
  - Updates dynamically as you navigate
  - Displays `0 / 0` when no changes exist
- **Visual Highlight** - Briefly highlights the target cell when navigating
  - 2-second highlight with CSS animation
  - Smooth scroll with centering


### Performance Optimizations

- Only changed rows are rendered by default; a "Show all rows" toggle switch reveals the full table
- Interleaved row sorting is computed in a single pass (positions precomputed once per row)
- One delegated tooltip listener set for the whole table (no per-cell listeners, no mouse-move tracking)
- Column widths are fitted to content once per render instead of reflowing during scroll

## How It Works 🔍

Excel Differ uses a multi-step pipeline to detect changes:

1. **File Parsing** - Reads Excel files using SheetJS into JavaScript objects
2. **Column Matching** - Matches columns by header content (not position)
3. **Row Matching** - Matches rows using user-selected Key Column as unique identifier
4. **Cell Comparison** - Compares matched cells and detects modifications

**Key Features:**
- ✅ Handles column reordering (matches by header name)
- ✅ Handles row reordering (matches by Key Column value)
- ✅ Detects added/deleted columns and rows
- ✅ Highlights modified cells with old → new display

**Important Design Decision:**
- **Row matching relies on Key Column values** - This enables accurate detection of row reordering, but requires the Key Column to contain stable unique identifiers
- If Key Column values change, rows cannot be matched correctly (see [Limitations](#limitations-️) for details)

📖 **[Read detailed technical documentation →](TECHNICAL.md)**

## Keyboard Shortcuts ⌨️

| Key         | Action          | Description                    |
| ----------- | --------------- | ------------------------------ |
| `←`         | Previous Change | Jump to previous changed row   |
| `→`         | Next Change     | Jump to next changed row       |
| `Shift + ←` | Previous Cell   | Jump to previous changed cell  |
| `Shift + →` | Next Cell       | Jump to next changed cell      |

_Note: Shortcuts stay active when buttons or the "Show all rows" toggle have focus; they are disabled while typing in text fields, number inputs and dropdowns_

## Limitations ⚠️

### Key Column Selection Required

**Issue:** Rows are matched using a single Key Column (user-selected)

**Requirements:**
- Must select a Key Column that exists in both files
- Key Column should contain stable, unique identifiers
- If the Key Column contains duplicate values, occurrences are paired in order of appearance (1st with 1st, 2nd with 2nd); extra occurrences appear as added/deleted rows. A unique key is still recommended
- No common columns = Cannot compare rows

**Impact:**
- If Key Column values change between files, rows cannot be matched
- All cells in unmatched rows may show as added/deleted

**Example:**
File A (using "ID" as key):
```
|  ID |  Name | Age|
| 101 | Peter | 34 |
```
File B (ID changed):
```
|  ID |  Name | Age|
| 102 | Peter | 34 | ← Different ID!
```
**Result:** Treated as different rows (one deleted, one added) ❌

**Solutions:**
1. ✅ **Use stable IDs** (employee ID, product code, order number)
2. ✅ **Add an ID column** if your data doesn't have unique keys
3. ✅ **Pre-process data** to ensure consistent IDs before comparison
4. ✅ **Select the correct Key Column** that best identifies your rows
5. ⚠️ **Avoid using auto-incremented numbers** that change between versions

---

### File Size
**Issue:** No size limit is enforced, but very large files can exhaust browser memory or become slow

**Reason:** Browser memory limitations

**Solutions:**
1. Split large files into smaller chunks
2. Filter to relevant date ranges before comparison
3. Remove unnecessary columns before uploading

---

### What's NOT Compared
- ❌ Cell formatting (colors, fonts, borders)
- ❌ Formulas (only computed values)
- ❌ Charts and images
- ❌ Merged cell structure (a merged range's value is read across the whole range and compared; the merge layout itself is not compared)
- ❌ Data validation rules
- ❌ Conditional formatting rules

**Alternative:** Use Excel's built-in "Compare and Merge Workbooks" for format comparison

## Use Cases 💼

### Perfect For

- **Version Control**: Compare different versions of Excel reports
- **Data Auditing**: Verify data changes in financial spreadsheets
- **Quality Assurance**: Validate data migrations or transformations
- **Collaboration**: Review changes made by team members
- **Configuration Management**: Track changes in Excel-based config files

### Not Suitable For

- **Format Comparison**: Use Excel's built-in compare for formatting changes
- **Large Dataset Analysis**: Consider database tools for millions of rows
- **Real-Time Collaboration**: Use Google Sheets or Excel Online instead
- **Formula Debugging**: Use Excel's formula auditing tools

## Troubleshooting 🔧

### Common Issues

**Files won't upload**

- Very large files can exceed browser memory; try splitting the file into smaller parts
- Ensure file format is .xlsx or .xls
- Try re-saving the file in Excel

**Comparison is slow**

- Large files may take 10-30 seconds to process
- Close other browser tabs to free up memory
- Try comparing smaller sections of data

**Changes not detected**

- Make sure you selected the sheets you want to compare in each file (sheet names do not need to match)
- Check that column headers match (letter case may differ)
- Verify data types are consistent

**Navigation buttons disabled**

- No changes detected in selected sheets
- Try selecting different sheets to compare

**No common columns found**

- Check that both files have at least one column with identical header names
- Headers are case-insensitive ("Email" matches "email")
- Try renaming columns in Excel to match before uploading
- Ensure both files use the same header row (adjust Header Row selection)

**Row numbers seem wrong**

- Check that you selected the correct Header Row for each file
- Excel row numbers are calculated as: Header Row + 1 + Data Row Index
- Example: If Header Row = 3, first data row should be 4

## Contributing 🤝

Contributions are welcome! Please feel free to submit a Pull Request.

1. Fork the repository
2. Create your feature branch (`git checkout -b feature/AmazingFeature`)
3. Commit your changes (`git commit -m 'Add some AmazingFeature'`)
4. Push to the branch (`git push origin feature/AmazingFeature`)
5. Open a Pull Request

### Development Guidelines

- Use ES6+ JavaScript with modules
- Follow existing code structure and naming conventions
- Add comprehensive comments for complex logic
- Test with various Excel file formats and sizes
- Ensure browser compatibility

## License 📄

This project is licensed under the MIT License - see the [LICENSE](LICENSE) file for details.

## Acknowledgments 🙏

- [SheetJS](https://sheetjs.com/) for the excellent Excel parsing library
- Inspired by diff tools like Beyond Compare, WinMerge, and Git diff
- Built with assistance from Claude AI (Anthropic)

## Support 💬

If you encounter issues or have questions:

- 🐛 [Report a bug](https://github.com/HackettLai/excel-differ/issues)
- 💡 [Request a feature](https://github.com/HackettLai/excel-differ/issues)

---

⭐ If you find this tool useful, please consider giving it a star on GitHub!

**Made with ❤️ by Hackett.Lai**
