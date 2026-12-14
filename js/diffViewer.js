/**
 * diffViewer.js
 * Excel Diff Viewer with Interleaved Row Sorting
 *
 * Responsibilities:
 * - Render unified diff table with side-by-side comparison
 * - Handle user interactions (sheet selection, key column selection, navigation)
 * - Support both key-based matching and position-based matching
 * - Display row changes (added/deleted/matched) with proper visual styling
 * - Implement interleaved sorting: deleted rows inserted before next new row position
 */

import DiffEngine from './diffEngine.js?v=231';

/**
 * DiffViewer Class
 * Main UI controller for rendering Excel comparison results
 * Handles table generation, change navigation, and user interactions
 */
class DiffViewer {
  constructor() {
    this.dataA = null; // Parsed data from first Excel file
    this.dataB = null; // Parsed data from second Excel file
    this.diffResults = null; // Comparison results from DiffEngine
    this.changedCells = []; // Array of all changed cells for navigation
    this.currentChangeIndex = -1; // Current position in change navigation
    this.changedRows = []; // Array of changed rows for row-level navigation (N/P)
    this.currentRowIndex = -1; // Current position in row navigation
    this.navMode = 'row'; // 'row' (arrow keys) or 'cell' (Shift + arrow keys)
    this.showAllRows = false; // false = show changed rows only (default)
    this.lastRender = null; // Last render request, so the show-all toggle can re-render
    this.tooltipEl = null; // Singleton tooltip element (delegated, positioned once per cell)
    this.tooltipCell = null; // Cell the tooltip is currently shown for
    this._columnWidthState = null; // Last measured column widths, so a browser resize can re-run the distribution step
    this._resizeTimer = null; // Debounce timer for the resize handler
    this.setupResizeHandler();
  }

  /**
   * init(dataA, dataB, diffResults)
   * Initialize the diff viewer with parsed Excel data and comparison results
   * Sets up dropdowns, auto-selects sheets, and prepares UI for comparison
   *
   * @param {Object} dataA - Parsed data from first Excel file
   * @param {Object} dataB - Parsed data from second Excel file
   * @param {Object} diffResults - Comparison results from DiffEngine
   */
  init(dataA, dataB, diffResults) {
    this.dataA = dataA;
    this.dataB = dataB;
    this.diffResults = diffResults;

    console.log('🔧 Initializing DiffViewer...');

    // Populate sheet selection dropdowns
    this.populateSheetDropdowns();

    // Auto-select first sheet in both files
    const sheetSelectA = document.getElementById('sheetSelectA');
    const sheetSelectB = document.getElementById('sheetSelectB');

    if (sheetSelectA && this.dataA.sheetNames?.[0]) {
      sheetSelectA.value = this.dataA.sheetNames[0];
      console.log(`✅ Auto-selected Sheet A: ${this.dataA.sheetNames[0]}`);
    }

    if (sheetSelectB && this.dataB.sheetNames?.[0]) {
      sheetSelectB.value = this.dataB.sheetNames[0];
      console.log(`✅ Auto-selected Sheet B: ${this.dataB.sheetNames[0]}`);
    }

    // Populate header row and key column dropdowns
    this.populateHeaderRowDropdowns();
    this.populateKeyColumnDropdown();

    // Setup event listeners
    this.setupSheetChangeListeners();
    this.setupChangeNavigation();
    this.setupShowAllToggle();

    console.log('✅ DiffViewer initialized');
  }

  /**
   * populateHeaderRowDropdowns()
   * Populate header row selection dropdowns for both files
   * Allows user to specify which row contains column headers (default: row 1)
   */
  populateHeaderRowDropdowns() {
    const sheetSelectA = document.getElementById('sheetSelectA');
    const sheetSelectB = document.getElementById('sheetSelectB');
    const headerRowA = document.getElementById('headerRowA');
    const headerRowB = document.getElementById('headerRowB');

    if (!headerRowA || !headerRowB) {
      console.error('❌ Header row dropdown elements not found');
      return;
    }

    const selectedSheetA = sheetSelectA?.value || this.dataA?.sheetNames?.[0];
    const selectedSheetB = sheetSelectB?.value || this.dataB?.sheetNames?.[0];

    const rowCountA = this.dataA?.sheets[selectedSheetA]?.rowCount || 50;
    const rowCountB = this.dataB?.sheets[selectedSheetB]?.rowCount || 50;

    // Populate dropdown A (max 50 rows)
    headerRowA.innerHTML = '';
    const maxRowsA = Math.min(rowCountA, 50);
    for (let i = 1; i <= maxRowsA; i++) {
      const option = document.createElement('option');
      option.value = i;
      option.textContent = `Row ${i}`;
      headerRowA.appendChild(option);
    }

    // Populate dropdown B (max 50 rows)
    headerRowB.innerHTML = '';
    const maxRowsB = Math.min(rowCountB, 50);
    for (let i = 1; i <= maxRowsB; i++) {
      const option = document.createElement('option');
      option.value = i;
      option.textContent = `Row ${i}`;
      headerRowB.appendChild(option);
    }

    // Default to row 1
    headerRowA.value = '1';
    headerRowB.value = '1';
  }

  /**
   * populateKeyColumnDropdown()
   * Populate key column selection dropdown with common columns from both sheets
   * Auto-selects columns named "email", "code", or "id" if available
   * Includes "(Use Row Position)" option for position-based matching
   */
  populateKeyColumnDropdown() {
    const keyColumnSelect = document.getElementById('keyColumnSelect');
    const sheetSelectA = document.getElementById('sheetSelectA');
    const sheetSelectB = document.getElementById('sheetSelectB');
    const headerRowA = document.getElementById('headerRowA');
    const headerRowB = document.getElementById('headerRowB');

    if (!keyColumnSelect) {
      console.error('❌ Key column dropdown not found');
      return;
    }

    const selectedSheetA = sheetSelectA?.value || this.dataA?.sheetNames?.[0];
    const selectedSheetB = sheetSelectB?.value || this.dataB?.sheetNames?.[0];
    const selectedHeaderA = parseInt(headerRowA?.value) || 1;
    const selectedHeaderB = parseInt(headerRowB?.value) || 1;

    const sheetA = this.dataA?.sheets[selectedSheetA]?.data || [];
    const sheetB = this.dataB?.sheets[selectedSheetB]?.data || [];

    if (sheetA.length === 0 || sheetB.length === 0) {
      console.warn('⚠️ One or both sheets are empty');
      keyColumnSelect.innerHTML = '<option value="">-- No data available --</option>';
      return;
    }

    const headerIndexA = selectedHeaderA - 1;
    const headerIndexB = selectedHeaderB - 1;

    if (headerIndexA >= sheetA.length || headerIndexB >= sheetB.length) {
      console.warn('⚠️ Invalid header row index');
      keyColumnSelect.innerHTML = '<option value="">-- Invalid header row --</option>';
      return;
    }

    // Extract headers from both sheets as { name, col } entries carrying
    // each header's REAL column letter. Blank headers are left out of the
    // list, but they must not shift the letters of the columns after
    // them: the old code filtered blanks out of a values array and then
    // computed letters from the filtered positions, which turned
    // "Speaker" (column F) into E whenever a blank header sat before it.
    const headersA = sheetA[headerIndexA] ? this.getHeaderEntries(sheetA[headerIndexA]) : [];
    const headersB = sheetB[headerIndexB] ? this.getHeaderEntries(sheetB[headerIndexB]) : [];

    // Find common columns between both sheets
    const commonColumns = this.findCommonColumns(headersA, headersB);

    // Build dropdown options
    keyColumnSelect.innerHTML = '';

    const defaultOption = document.createElement('option');
    defaultOption.value = '';
    defaultOption.textContent = '── Select Key Column ──';
    keyColumnSelect.appendChild(defaultOption);

    const rowPositionOption = document.createElement('option');
    rowPositionOption.value = '__ROW_POSITION__';
    rowPositionOption.textContent = '(Use Row Position)';
    keyColumnSelect.appendChild(rowPositionOption);

    const separator = document.createElement('option');
    separator.disabled = true;
    separator.textContent = '────────────────────────';
    keyColumnSelect.appendChild(separator);

    // If no common columns, default to row position matching
    if (commonColumns.length === 0) {
      keyColumnSelect.value = '__ROW_POSITION__';
    } else {
      let autoSelected = false;

      // Add common columns to dropdown
      commonColumns.forEach((col) => {
        if (!col.name) return;

        const option = document.createElement('option');
        // The value carries EACH file's own letter for this column
        // ("G|H"): columns are matched by name, so the same logical
        // column can sit at different letters in the two files, and
        // key matching must read each file with its own letter.
        option.value = `${col.indexA}|${col.indexB}`;
        option.textContent = col.name;

        // Auto-select columns named "email", "code", or "id"
        const lowerName = col.name.toLowerCase();
        if (!autoSelected && (lowerName.includes('email') || lowerName.includes('code') || lowerName.includes('id'))) {
          option.selected = true;
          autoSelected = true;
        }

        keyColumnSelect.appendChild(option);
      });

      // If no auto-selection, default to first common column
      if (!autoSelected && commonColumns.length > 0) {
        keyColumnSelect.value = `${commonColumns[0].indexA}|${commonColumns[0].indexB}`;
      }
    }
  }

  /**
   * getHeaderEntries(headerRow)
   * Build the header list for a header row object (keyed by column
   * letter): one { name, col } entry per non-blank header, in column
   * order, with duplicate names made unique by occurrence ("Session
   * Time", "Session Time (2)", ...) via uniquifyHeaderRow, so a
   * duplicated header stays selectable instead of being dropped.
   *
   * @param {Object} headerRow - Header row keyed by column letter
   * @returns {Array<Object>} Array of { name, col }
   */
  getHeaderEntries(headerRow) {
    const unique = this.uniquifyHeaderRow(headerRow);

    return Object.keys(unique)
      .sort((a, b) => a.length - b.length || a.localeCompare(b))
      .filter((col) => String(unique[col] || '').trim())
      .map((col) => ({ name: String(unique[col]).trim(), col }));
  }

  /**
   * uniquifyHeaderRow(headerRow)
   * Return a copy of a header row (object keyed by column letter) in
   * which duplicate header names are made unique by occurrence: the
   * first "Session Time" keeps its name, the second becomes
   * "Session Time (2)", and so on. Counting is case-insensitive and
   * names are trimmed first; blank headers stay blank. Applying it
   * twice is a no-op. Same rule as DiffEngine.uniquifyHeaderRow, so the
   * dropdown, the engine and the rendered table all use identical names
   * for the same logical column.
   *
   * @param {Object} headerRow - Header row keyed by column letter
   * @returns {Object} New header row object with unique names
   */
  uniquifyHeaderRow(headerRow) {
    if (!headerRow) return headerRow;

    const result = {};
    const counts = new Map();
    const used = new Set();

    Object.keys(headerRow).forEach((col) => {
      const raw = headerRow[col];
      const name = String(raw || '').trim();

      if (!name) {
        result[col] = raw;
        return;
      }

      const key = name.toLowerCase();
      let n = (counts.get(key) || 0) + 1;
      let unique = n === 1 ? name : `${name} (${n})`;

      // Guard against a literal header that already looks suffixed
      while (used.has(unique.toLowerCase())) {
        n++;
        unique = `${name} (${n})`;
      }

      counts.set(key, n);
      used.add(unique.toLowerCase());
      result[col] = unique;
    });

    return result;
  }

  /**
   * findCommonColumns(headersA, headersB)
   * Find columns that exist in both sheets with matching names (case-insensitive)
   * Returns array of common columns with their names and column letters
   *
   * @param {Array<Object>} headersA - Header entries { name, col } from first sheet
   * @param {Array<Object>} headersB - Header entries { name, col } from second sheet
   * @returns {Array<Object>} Array of common columns with { name, colIndex, indexA, indexB }
   */
  findCommonColumns(headersA, headersB) {
    const commonColumns = [];

    headersA.forEach(({ name, col }) => {
      const normalizedA = name.toLowerCase();

      const match = headersB.find(({ name: nameB }) => nameB.toLowerCase() === normalizedA);

      if (match) {
        commonColumns.push({
          name: name,
          colIndex: col,
          indexA: col,
          indexB: match.col,
        });
      }
    });

    return commonColumns;
  }

  /**
   * getColumnLetter(index)
   * Convert column index (0-based) to Excel column letter (A, B, C, ..., Z, AA, AB, ...)
   *
   * @param {number} index - Zero-based column index
   * @returns {string} Excel column letter
   */
  getColumnLetter(index) {
    let letter = '';
    while (index >= 0) {
      letter = String.fromCharCode((index % 26) + 65) + letter;
      index = Math.floor(index / 26) - 1;
    }
    return letter;
  }

  /**
   * setupSheetChangeListeners()
   * Setup event listeners for sheet and header row selection changes
   * Updates key column dropdown when selections change
   */
  setupSheetChangeListeners() {
    const sheetSelectA = document.getElementById('sheetSelectA');
    const sheetSelectB = document.getElementById('sheetSelectB');
    const headerRowA = document.getElementById('headerRowA');
    const headerRowB = document.getElementById('headerRowB');

    if (sheetSelectA) {
      sheetSelectA.addEventListener('change', () => {
        this.updateHeaderRowDropdown('A');
        this.populateKeyColumnDropdown();
      });
    }

    if (sheetSelectB) {
      sheetSelectB.addEventListener('change', () => {
        this.updateHeaderRowDropdown('B');
        this.populateKeyColumnDropdown();
      });
    }

    if (headerRowA) {
      headerRowA.addEventListener('change', () => {
        this.populateKeyColumnDropdown();
      });
    }

    if (headerRowB) {
      headerRowB.addEventListener('change', () => {
        this.populateKeyColumnDropdown();
      });
    }
  }

  /**
   * updateHeaderRowDropdown(type)
   * Update header row dropdown when sheet selection changes
   * Rebuilds dropdown options based on selected sheet's row count
   *
   * @param {string} type - 'A' or 'B' to specify which file
   */
  updateHeaderRowDropdown(type) {
    const sheetSelect = document.getElementById(`sheetSelect${type}`);
    const headerRowSelect = document.getElementById(`headerRow${type}`);
    const data = type === 'A' ? this.dataA : this.dataB;

    if (!sheetSelect || !headerRowSelect || !data) return;

    const selectedSheet = sheetSelect.value;
    const rowCount = data.sheets[selectedSheet]?.rowCount || 20;

    headerRowSelect.innerHTML = '';
    const maxRows = Math.min(rowCount, 50);
    for (let i = 1; i <= maxRows; i++) {
      const option = document.createElement('option');
      option.value = i;
      option.textContent = `Row ${i}`;
      headerRowSelect.appendChild(option);
    }

    headerRowSelect.value = '1';
  }

  /**
   * findMatchingSheet()
   * Find sheets with matching names between both files
   * Used for auto-selection if sheet names match
   *
   * @returns {Object|null} { sheetA, sheetB } or null if no match found
   */
  findMatchingSheet() {
    if (!this.dataA.sheetNames || !this.dataB.sheetNames) return null;

    for (let sheetA of this.dataA.sheetNames) {
      if (this.dataB.sheetNames.includes(sheetA)) {
        return { sheetA, sheetB: sheetA };
      }
    }

    return null;
  }

  /**
   * populateSheetDropdowns()
   * Populate sheet selection dropdowns for both files
   * Shows all available sheets from both Excel files
   */
  populateSheetDropdowns() {
    const sheetSelectA = document.getElementById('sheetSelectA');
    const sheetSelectB = document.getElementById('sheetSelectB');

    if (!sheetSelectA || !sheetSelectB) {
      console.error('Sheet dropdown elements not found');
      return;
    }

    sheetSelectA.innerHTML = '';
    sheetSelectB.innerHTML = '';

    // A sheet that exists in only one file gets a badge in its dropdown:
    // it cannot be compared, and selecting it shows the sheet on its own
    // with every row marked added/deleted (see renderSingleSheet).
    if (this.dataA && this.dataA.sheetNames) {
      const namesB = this.dataB?.sheetNames || [];
      this.dataA.sheetNames.forEach((sheetName) => {
        const option = document.createElement('option');
        option.value = sheetName;
        option.textContent = namesB.includes(sheetName) ? sheetName : `${sheetName} (only in File A)`;
        sheetSelectA.appendChild(option);
      });
    }

    if (this.dataB && this.dataB.sheetNames) {
      const namesA = this.dataA?.sheetNames || [];
      this.dataB.sheetNames.forEach((sheetName) => {
        const option = document.createElement('option');
        option.value = sheetName;
        option.textContent = namesA.includes(sheetName) ? sheetName : `${sheetName} (only in File B)`;
        sheetSelectB.appendChild(option);
      });
    }
  }

  /**
   * compareSelectedSheets()
   * Compare currently selected sheets with specified header rows and key column
   * Triggers either key-based matching or position-based matching
   * Called when user clicks "Compare" button
   */
  compareSelectedSheets() {
    const sheetSelectA = document.getElementById('sheetSelectA');
    const sheetSelectB = document.getElementById('sheetSelectB');
    const headerRowA = document.getElementById('headerRowA');
    const headerRowB = document.getElementById('headerRowB');
    const keyColumnSelect = document.getElementById('keyColumnSelect');

    if (!sheetSelectA || !sheetSelectB || !headerRowA || !headerRowB || !keyColumnSelect) {
      console.error('Selection elements not found');
      return;
    }

    const selectedSheetA = sheetSelectA.value;
    const selectedSheetB = sheetSelectB.value;
    const selectedHeaderA = parseInt(headerRowA.value) || 1;
    const selectedHeaderB = parseInt(headerRowB.value) || 1;
    const selectedKeyColumn = keyColumnSelect.value;

    if (!selectedSheetA || !selectedSheetB) {
      console.error('⚠️ Please select sheets to compare');
      return;
    }

    // A sheet that exists in only one file cannot be compared with
    // anything: show it on its own, every row marked added (only in
    // File B) or deleted (only in File A), instead of silently pairing
    // it with an unrelated sheet from the other file. No key column is
    // needed for this view, so it runs before the key check below.
    const namesA = this.dataA?.sheetNames || [];
    const namesB = this.dataB?.sheetNames || [];
    const onlyInB = selectedSheetA !== selectedSheetB && !namesA.includes(selectedSheetB);
    const onlyInA = selectedSheetA !== selectedSheetB && !namesB.includes(selectedSheetA);

    if (onlyInB || onlyInA) {
      this.renderSingleSheet(selectedSheetA, selectedSheetB, selectedHeaderA, selectedHeaderB, onlyInB ? 'B' : 'A');
      return;
    }

    // Both sheets exist in both files but under different names: the
    // comparison runs, with a warning banner so the pairing is never
    // mistaken for a same-sheet comparison.
    const mismatchNotice =
      selectedSheetA !== selectedSheetB
        ? `You are comparing two different sheets: "${selectedSheetA}" (File A) and "${selectedSheetB}" (File B). To compare a sheet with itself, pick the same name on both sides.`
        : null;

    if (!selectedKeyColumn) {
      console.error('⚠️ Please select a Key Column or "Use Row Position"');
      return;
    }

    let sheetA = this.dataA.sheets[selectedSheetA]?.data || [];
    let sheetB = this.dataB.sheets[selectedSheetB]?.data || [];

    // Adjust data based on header row selection
    sheetA = this.adjustDataForHeaderRow(sheetA, selectedHeaderA);
    sheetB = this.adjustDataForHeaderRow(sheetB, selectedHeaderB);

    if (sheetA.length === 0 || sheetB.length === 0) {
      console.error('⚠️ Selected sheet is empty');
      return;
    }

    if (selectedKeyColumn === '__ROW_POSITION__') {
      // Position-based matching
      console.log('🔢 Using row position matching');
      this.compareByRowPosition(sheetA, sheetB, selectedHeaderA, selectedHeaderB, mismatchNotice);
    } else {
      // Key-based matching. The dropdown value is "colA|colB": the key
      // column is matched by name and can sit at a different letter in
      // each file, so each side keeps its own letter from here on.
      const [keyColA, keyColB] = selectedKeyColumn.split('|');
      const keyColumns = { colA: keyColA, colB: keyColB || keyColA };
      console.log(`🔑 Using key columns: ${keyColumns.colA} (A) / ${keyColumns.colB} (B)`);

      const diffEngine = new DiffEngine();
      const singleSheetDiff = diffEngine.compareSheets(sheetA, sheetB, keyColumns, selectedHeaderA, selectedHeaderB);

      singleSheetDiff.sheetName = `${selectedSheetA} vs ${selectedSheetB}`;
      singleSheetDiff.headerRowA = selectedHeaderA;
      singleSheetDiff.headerRowB = selectedHeaderB;
      singleSheetDiff.notice = mismatchNotice;

      this.renderUnifiedTable(singleSheetDiff, keyColumns);
    }
  }

  /**
   * renderSingleSheet(selectedSheetA, selectedSheetB, headerRowA, headerRowB, side)
   * Render a sheet that exists in only one of the two files. There is
   * nothing to compare it with, so the sheet is shown on its own through
   * the normal unified table: the missing side is an empty data set,
   * which makes every column and every row come out as added (side 'B',
   * sheet only in File B) or deleted (side 'A', sheet only in File A).
   * A banner above the table states plainly what is being shown.
   *
   * @param {string} selectedSheetA - Selected sheet name in File A
   * @param {string} selectedSheetB - Selected sheet name in File B
   * @param {number} headerRowA - Header row number for File A
   * @param {number} headerRowB - Header row number for File B
   * @param {string} side - 'B' when the sheet exists only in File B, 'A' when only in File A
   */
  renderSingleSheet(selectedSheetA, selectedSheetB, headerRowA, headerRowB, side) {
    if (side === 'B') {
      let sheetB = this.dataB.sheets[selectedSheetB]?.data || [];
      sheetB = this.adjustDataForHeaderRow(sheetB, headerRowB);

      if (sheetB.length === 0) {
        console.error('⚠️ Selected sheet is empty');
        return;
      }

      const singleSheetDiff = {
        oldData: [],
        newData: sheetB,
        differences: [],
        rowChanges: [],
        headerRowA: 1,
        headerRowB: headerRowB,
        sheetName: selectedSheetB,
        notice: `Sheet "${selectedSheetB}" exists only in File B (new sheet). Every row is shown as added; File A has no sheet to compare it with.`,
      };

      this.renderUnifiedTable(singleSheetDiff, 'A');
    } else {
      let sheetA = this.dataA.sheets[selectedSheetA]?.data || [];
      sheetA = this.adjustDataForHeaderRow(sheetA, headerRowA);

      if (sheetA.length === 0) {
        console.error('⚠️ Selected sheet is empty');
        return;
      }

      const singleSheetDiff = {
        oldData: sheetA,
        newData: [],
        differences: [],
        rowChanges: [],
        headerRowA: headerRowA,
        headerRowB: 1,
        sheetName: selectedSheetA,
        notice: `Sheet "${selectedSheetA}" exists only in File A (removed in File B). Every row is shown as deleted; File B has no sheet to compare it with.`,
      };

      this.renderUnifiedTable(singleSheetDiff, 'A');
    }
  }

  /**
   * adjustDataForHeaderRow(data, headerRow)
   * Slice data array to start from the specified header row
   * Ensures header row is treated as row 0 in the returned array
   *
   * @param {Array<Object>} data - Sheet data
   * @param {number} headerRow - Header row number (1-based)
   * @returns {Array<Object>} Adjusted data starting from header row
   */
  adjustDataForHeaderRow(data, headerRow) {
    if (!data || data.length === 0) return data;

    const headerIndex = headerRow - 1;

    if (headerIndex < 0 || headerIndex >= data.length) {
      console.warn(`Invalid header row ${headerRow}, using row 1`);
      return data;
    }

    const adjusted = data.slice(headerIndex);

    // Make the header row's names unique (see uniquifyHeaderRow) so
    // name-keyed column matching downstream cannot collapse duplicate
    // headers into one column. The sliced array is new, and the header
    // row is replaced by a copy, so the stored parsed data is untouched.
    if (adjusted.length > 0) {
      adjusted[0] = this.uniquifyHeaderRow(adjusted[0]);
    }

    return adjusted;
  }

  /**
   * renderUnifiedTable(sheetDiff, keyColumn)
   * Render unified diff table showing side-by-side comparison
   * Displays added/deleted/modified rows with visual highlighting
   * Uses interleaved sorting: deleted rows inserted before next new row position
   *
   * @param {Object} sheetDiff - Comparison results from DiffEngine
   * @param {string} keyColumn - Key column used for matching
   */
  renderUnifiedTable(sheetDiff, keyColumn = 'A') {
    const container = document.getElementById('unifiedTableContainer');
    if (!container) {
      console.error('unifiedTableContainer element not found');
      return;
    }

    // Remember this render so the "Show all rows" toggle can re-run it
    this.lastRender = { mode: 'key', sheetDiff, keyColumn };

    container.innerHTML = '';

    if (sheetDiff.notice) {
      const notice = document.createElement('div');
      notice.className = 'sheet-notice';
      notice.textContent = sheetDiff.notice;
      container.appendChild(notice);
    }

    const table = document.createElement('table');
    table.className = 'unified-table diff-table';

    const thead = this.buildUnifiedHeader(sheetDiff);
    table.appendChild(thead);

    const tbody = this.buildUnifiedBody(sheetDiff, keyColumn);
    table.appendChild(tbody);

    const wrapper = document.createElement('div');
    wrapper.className = 'table-wrapper';
    wrapper.appendChild(table);

    container.appendChild(wrapper);
    this.applyColumnWidths(table);

    if (tbody.children.length === 0) {
      const msg = document.createElement('p');
      msg.className = 'no-changes-message';
      msg.textContent = this.showAllRows
        ? 'No data rows to display.'
        : 'No changed rows. Turn on "Show all rows" to see the full table.';
      container.appendChild(msg);
    }

    this.syncShowAllToggle();
    this.collectChanges();
    this.setupCellClickNavigation();
    this.setupTooltipDelegation();
  }

  /**
   * setupShowAllToggle()
   * Bind the "Show all rows" checkbox. Default is off: only changed rows
   * are rendered, which keeps large sheets fast.
   */
  setupShowAllToggle() {
    const toggle = document.getElementById('showAllRowsToggle');
    if (!toggle) return;

    toggle.checked = this.showAllRows;
    toggle.onchange = () => {
      this.showAllRows = toggle.checked;
      this.rerenderLast();
    };
  }

  /**
   * syncShowAllToggle()
   * Keep the checkbox in step with the current filter state
   */
  syncShowAllToggle() {
    const toggle = document.getElementById('showAllRowsToggle');
    if (toggle) toggle.checked = this.showAllRows;
  }

  /**
   * rerenderLast()
   * Re-run the most recent render (used when the show-all toggle changes)
   */
  rerenderLast() {
    if (!this.lastRender) return;

    if (this.lastRender.mode === 'key') {
      this.renderUnifiedTable(this.lastRender.sheetDiff, this.lastRender.keyColumn);
    } else {
      this.renderUnifiedTableByPosition(
        this.lastRender.sheetDiff,
        this.lastRender.headerRowA,
        this.lastRender.headerRowB
      );
    }
  }

  /**
   * setupCellClickNavigation()
   * Setup click listeners on changed cells for navigation
   * Allows user to click on changed cells to navigate to them
   */
  setupCellClickNavigation() {
    const table = document.querySelector('#unifiedTableContainer .diff-table');
    if (!table) return;

    const tbody = table.querySelector('tbody');
    if (!tbody) return;

    tbody.addEventListener('click', (e) => {
      const clickedCell = e.target.closest('td');
      if (!clickedCell) return;

      const isChangedCell = clickedCell.classList.contains('cell-modified') || clickedCell.classList.contains('cell-added') || clickedCell.classList.contains('cell-deleted');

      if (!isChangedCell) return;

      const clickedRow = clickedCell.closest('tr');

      for (let i = 0; i < this.changedCells.length; i++) {
        const { row, cell } = this.changedCells[i];

        if (row === clickedRow && cell === clickedCell) {
          this.currentChangeIndex = i;

          // Keep the row position in sync, so N/P continues from this row
          const rowIdx = this.changedRows.findIndex((r) => r.row === clickedRow);
          if (rowIdx >= 0) this.currentRowIndex = rowIdx;

          this.navMode = 'row';
          this.updateNavigationUI();
          this.scrollToChange(clickedCell);
          return;
        }
      }
    });
  }

  /**
   * getUnifiedColumns(sheetDiff)
   * Build unified column list merging columns from both sheets
   * Handles added/deleted columns and blank columns
   * Returns columns in new file's order, with deleted columns appended at end
   *
   * @param {Object} sheetDiff - Comparison results
   * @returns {Array<Object>} Array of unified columns with { header, oldCol, newCol, type }
   */
  getUnifiedColumns(sheetDiff) {
    const oldHeaders = sheetDiff.oldData[0] || {};
    const newHeaders = sheetDiff.newData[0] || {};

    const headerMap = new Map();

    const normalizeHeader = (header) => {
      return String(header || '')
        .trim()
        .toLowerCase();
    };

    // Process old file headers
    Object.keys(oldHeaders).forEach((col) => {
      const content = String(oldHeaders[col] || '').trim();

      if (content) {
        const normalized = normalizeHeader(content);

        headerMap.set(normalized, {
          originalA: content,
          originalB: null,
          oldCol: col,
          newCol: null,
        });
      } else {
        headerMap.set(`__empty_old_${col}`, {
          originalA: '',
          originalB: null,
          oldCol: col,
          newCol: null,
        });
      }
    });

    // Process new file headers
    Object.keys(newHeaders).forEach((col) => {
      const content = String(newHeaders[col] || '').trim();

      if (content) {
        const normalized = normalizeHeader(content);

        if (headerMap.has(normalized)) {
          const existing = headerMap.get(normalized);
          existing.originalB = content;
          existing.newCol = col;
        } else {
          headerMap.set(normalized, {
            originalA: null,
            originalB: content,
            oldCol: null,
            newCol: col,
          });
        }
      } else {
        const key = `__empty_new_${col}`;

        const oldEmptyKey = `__empty_old_${col}`;
        if (headerMap.has(oldEmptyKey)) {
          headerMap.get(oldEmptyKey).newCol = col;
          headerMap.set(`__empty_both_${col}`, headerMap.get(oldEmptyKey));
          headerMap.delete(oldEmptyKey);
        } else {
          headerMap.set(key, {
            originalA: null,
            originalB: '',
            oldCol: null,
            newCol: col,
          });
        }
      }
    });

    const result = [];
    const processedHeaders = new Set();

    // First pass: Add columns in new file's order
    Object.keys(newHeaders).forEach((newCol) => {
      for (let [normalized, mapping] of headerMap) {
        if (mapping.newCol === newCol && !processedHeaders.has(normalized)) {
          processedHeaders.add(normalized);

          const displayName = mapping.originalB || mapping.originalA || '(Blank Column)';

          result.push({
            header: displayName.startsWith('__empty_') ? '(Blank Column)' : displayName,
            oldCol: mapping.oldCol,
            newCol: mapping.newCol,
            type: mapping.oldCol && mapping.newCol ? 'normal' : mapping.oldCol ? 'deleted' : 'added',
          });
          break;
        }
      }
    });

    // Second pass: Add deleted columns (only in old file)
    for (let [normalized, mapping] of headerMap) {
      if (!processedHeaders.has(normalized)) {
        const displayName = mapping.originalA || mapping.originalB || '(Blank Column)';

        result.push({
          header: displayName.startsWith('__empty_') ? '(Blank Column)' : displayName,
          oldCol: mapping.oldCol,
          newCol: mapping.newCol,
          type: 'deleted',
        });
      }
    }

    return result;
  }

  /**
   * buildUnifiedHeader(sheetDiff)
   * Build table header with two rows:
   * - Row 1: Column letters (with +/- prefix for added/deleted columns)
   * - Row 2: Column names
   *
   * @param {Object} sheetDiff - Comparison results
   * @returns {HTMLElement} Table header element
   */
  buildUnifiedHeader(sheetDiff) {
    const thead = document.createElement('thead');
    const unifiedColumns = this.getUnifiedColumns(sheetDiff);

    // Row 1: Index columns + Column letters
    const tr1 = document.createElement('tr');

    const th1Old = document.createElement('th');
    th1Old.className = 'index-col';
    th1Old.textContent = 'Old';
    th1Old.rowSpan = 2;
    tr1.appendChild(th1Old);

    const th1New = document.createElement('th');
    th1New.className = 'index-col';
    th1New.textContent = 'New';
    th1New.rowSpan = 2;
    tr1.appendChild(th1New);

    unifiedColumns.forEach((col) => {
      const th = document.createElement('th');

      let colLabel = col.newCol || col.oldCol;

      if (col.type === 'added') {
        th.className = 'col-added';
        colLabel = `+${col.newCol}`;
      } else if (col.type === 'deleted') {
        th.className = 'col-deleted';
        colLabel = `−${col.oldCol}`;
      }

      // Blank columns render narrow (see styles.css): the letter in
      // this row already identifies the column
      if (col.header === '(Blank Column)') {
        th.classList.add('blank-column');
      }

      th.textContent = colLabel;
      tr1.appendChild(th);
    });

    // Row 2: Column names
    const tr2 = document.createElement('tr');

    unifiedColumns.forEach((col) => {
      const th = document.createElement('th');

      if (col.type === 'added') {
        th.className = 'col-added';
      } else if (col.type === 'deleted') {
        th.className = 'col-deleted';
      }

      if (col.header === '(Blank Column)') {
        // No name to show: keep the cell empty (the letter row above
        // identifies the column) and put the label in the tooltip
        th.classList.add('blank-column');
        th.title = '(Blank Column)';
        th.textContent = '';
      } else {
        th.textContent = col.header;
      }

      tr2.appendChild(th);
    });

    thead.appendChild(tr1);
    thead.appendChild(tr2);
    return thead;
  }

  /**
   * applyColumnWidths(table)
   * Fit each column to its content, capped at 400px, and pin the result
   * with a colgroup + table-layout: fixed:
   * - Widths are measured with a canvas using the table's own font, over
   *   the header name and every rendered cell's text (only rendered rows
   *   exist in the DOM, so widths always fit what is on screen; toggling
   *   "Show all rows" re-renders and re-measures).
   * - Index (Old/New) and blank columns keep fixed narrow widths and do
   *   not take part in the distribution below.
   * - If the fitted table is narrower than the container, the leftover
   *   space is shared equally between the data columns so the table
   *   fills the available width. If it is wider, it scrolls as before.
   *
   * @param {HTMLTableElement} table - The built (and attached) table
   */
  applyColumnWidths(table) {
    const theadRows = table.querySelectorAll('thead tr');
    if (theadRows.length < 2 || !table.tBodies[0]) return;

    const letterCells = theadRows[0].children; // 2 index th + 1 th per column
    const nameCells = theadRows[1].children; // 1 th per data column
    const colCount = letterCells.length;
    if (colCount <= 2) return;

    const MAX_W = 400;
    const MIN_W = 48;
    const BLANK_W = 58;
    const INDEX_W = 56;
    const PAD = 24; // cell padding (10px x 2) + borders + slack

    if (!this._measureCtx) {
      this._measureCtx = document.createElement('canvas').getContext('2d');
    }
    const ctx = this._measureCtx;
    const cellFont = getComputedStyle(table).font;
    const headerFont = `600 ${cellFont}`;

    const widths = [INDEX_W, INDEX_W];
    const fixed = [true, true]; // index columns never join the distribution
    for (let i = 2; i < colCount; i++) {
      const isBlank = letterCells[i].classList.contains('blank-column');
      fixed.push(isBlank);
      if (isBlank) {
        widths.push(BLANK_W);
        continue;
      }
      ctx.font = headerFont;
      const headerW = ctx.measureText(nameCells[i - 2].textContent || '').width;
      widths.push(Math.min(MAX_W, Math.max(MIN_W, Math.ceil(headerW) + PAD)));
    }

    ctx.font = cellFont;
    const rows = table.tBodies[0].rows;
    for (let r = 0; r < rows.length; r++) {
      const cells = rows[r].cells;
      for (let c = 2; c < colCount; c++) {
        if (fixed[c]) continue;
        const td = cells[c];
        if (!td) continue;
        const text = (td.textContent || '').replace(/\s+/g, ' ').trim();
        if (!text) continue;
        const w = Math.ceil(ctx.measureText(text).width) + PAD;
        if (w > widths[c]) widths[c] = Math.min(MAX_W, w);
      }
    }

    const container = document.getElementById('unifiedTableContainer');
    const available = container ? container.clientWidth - 2 : 0; // wrapper borders

    // Remember the measured (pre-distribution) widths: on a browser
    // resize only the distribution step below needs to run again, the
    // content measurements do not depend on the viewport.
    this._columnWidthState = {
      table,
      baseWidths: [...widths],
      fixed: [...fixed],
      available,
    };

    const { widths: finalWidths, total } = this.distributeWidths(widths, fixed, available);
    this.setTableWidths(table, finalWidths, total);
  }

  /**
   * distributeWidths(baseWidths, fixedFlags, available)
   * Share any leftover container space equally between the flexible
   * (non-index, non-blank) columns so the table fills the available
   * width. Returns the final widths and their total; when the fitted
   * table is already wider than the container it is returned as-is
   * and the table scrolls.
   */
  distributeWidths(baseWidths, fixedFlags, available) {
    const widths = [...baseWidths];
    let total = widths.reduce((sum, w) => sum + w, 0);
    if (available > total) {
      const flexCols = [];
      for (let c = 0; c < widths.length; c++) {
        if (!fixedFlags[c]) flexCols.push(c);
      }
      if (flexCols.length > 0) {
        const extra = (available - total) / flexCols.length;
        flexCols.forEach((c) => {
          widths[c] += extra;
        });
        total = available;
      }
    }
    return { widths, total };
  }

  /**
   * setTableWidths(table, widths, total)
   * Pin widths on the table with a colgroup + table-layout: fixed.
   * Any colgroup from a previous call is replaced, never stacked.
   */
  setTableWidths(table, widths, total) {
    const existing = table.querySelector ? table.querySelector('colgroup') : null;
    if (existing) existing.remove();

    const colgroup = document.createElement('colgroup');
    widths.forEach((w) => {
      const col = document.createElement('col');
      col.style.width = `${Math.round(w)}px`;
      colgroup.appendChild(col);
    });
    table.insertBefore(colgroup, table.firstChild);
    table.classList.add('fixed-widths');
    table.style.width = `${Math.round(total)}px`;
  }

  /**
   * reapplyColumnWidths()
   * Re-run only the distribution step for the currently rendered table
   * after the browser window changed size, using the widths measured
   * at render time. No-op when nothing is rendered or the container
   * width has not actually changed.
   */
  reapplyColumnWidths() {
    const state = this._columnWidthState;
    if (!state || !state.table) return;
    // The stored table may have been replaced by a re-render (which
    // stores fresh state) or removed; only touch a table still shown.
    if (typeof document !== 'undefined' && document.contains && !document.contains(state.table)) return;

    const container = document.getElementById('unifiedTableContainer');
    if (!container) return;
    const available = container.clientWidth - 2; // wrapper borders
    if (available === state.available) return;
    state.available = available;

    const { widths, total } = this.distributeWidths(state.baseWidths, state.fixed, available);
    this.setTableWidths(state.table, widths, total);
  }

  /**
   * setupResizeHandler()
   * Column widths used to be computed once at render time, so resizing
   * the browser left the table at its old width (blank space when the
   * window grew, needless scrolling when it shrank). Listen for resize
   * (debounced) and re-run the distribution step. Bound once.
   */
  setupResizeHandler() {
    if (this._resizeHandlerBound) return;
    if (typeof window === 'undefined' || !window.addEventListener) return;
    this._resizeHandlerBound = true;
    window.addEventListener('resize', () => {
      if (this._resizeTimer) clearTimeout(this._resizeTimer);
      this._resizeTimer = setTimeout(() => this.reapplyColumnWidths(), 150);
    });
  }

  /**
   * buildUnifiedBody(sheetDiff, keyColumn)
   * Build table body with all rows (matched/added/deleted)
   * Uses interleaved sorting: deleted rows appear before next new row position
   * Applies visual styling to changed/added/deleted cells and rows
   *
   * @param {Object} sheetDiff - Comparison results from DiffEngine
   * @param {string} keyColumn - Key column used for matching
   * @returns {HTMLElement} Table body element
   */
  buildUnifiedBody(sheetDiff, keyColumn = 'A') {
    const tbody = document.createElement('tbody');
    const allRows = this.getAllRows(sheetDiff, keyColumn);
    const unifiedColumns = this.getUnifiedColumns(sheetDiff);
    const cellChanges = this.buildCellChangeMap(sheetDiff.differences);

    allRows.forEach((rowInfo) => {
      // Determine row type by presence of old/new index
      let rowType = null;

      if (rowInfo.oldIndex !== null && rowInfo.newIndex !== null) {
        rowType = 'matched';
      } else if (rowInfo.oldIndex !== null && rowInfo.newIndex === null) {
        rowType = 'deleted';
      } else if (rowInfo.oldIndex === null && rowInfo.newIndex !== null) {
        rowType = 'added';
      }

      // Compute cell values first (no DOM yet), so unchanged rows can be
      // skipped cheaply when "Show all rows" is off. DOM nodes for skipped
      // rows are never created, which is what keeps large sheets fast.
      // Note: the cell-change map is keyed by the OLD row index (the engine
      // records the old row number), so look changes up by oldIndex first.
      // Looking up by newIndex first missed the highlight whenever a matched
      // row had moved to a different position in the new file.
      const cellVals = unifiedColumns.map((col) => {
        const oldValue = col.oldCol ? rowInfo.oldRow?.[col.oldCol] ?? null : null;
        const newValue = col.newCol ? rowInfo.newRow?.[col.newCol] ?? null : null;
        const cellKey = `${rowInfo.oldIndex ?? rowInfo.newIndex}-${String(col.header || '').trim().toLowerCase()}`;
        // Cell-change records are keyed by the OLD row number and only
        // exist for matched rows. Looking one up for an added/deleted row
        // (which falls back to its new index) can hit a DIFFERENT row's
        // record when the numbers coincide, and the row would then render
        // that other row's modified highlight. Added/deleted rows never
        // take a cellDiff: their whole row is already the change.
        const cellDiff = rowType === 'matched' ? cellChanges.get(cellKey) : undefined;
        return { col, oldValue, newValue, cellDiff };
      });

      // A matched row counts as changed only when a cell in a column
      // present in BOTH files changed. A cell that differs only because
      // its whole column was added/deleted is a sheet-level change (the
      // header already shows it), not a change to this row: counting it
      // would mark every row changed whenever a column is added or
      // deleted, and the "Show all rows" toggle would stop filtering
      // anything. This is the same rule navigation already uses.
      const rowChanged =
        rowType !== 'matched' ||
        cellVals.some(
          ({ col, oldValue, newValue }) =>
            col.type === 'normal' && (oldValue ?? '') !== (newValue ?? '')
        );

      if (!this.showAllRows && !rowChanged) return;

      const tr = document.createElement('tr');

      // Apply row-level styling
      if (rowType === 'added') {
        tr.className = 'row-added';
      } else if (rowType === 'deleted') {
        tr.className = 'row-deleted';
      }
      tr.dataset.rowType = rowType;

      // Old Index column
      const tdOldIdx = document.createElement('td');
      tdOldIdx.className = 'index-cell old-idx';
      tdOldIdx.textContent = rowInfo.oldIndex !== null ? rowInfo.oldIndex : '-';
      tr.appendChild(tdOldIdx);

      // New Index column
      const tdNewIdx = document.createElement('td');
      tdNewIdx.className = 'index-cell new-idx';
      tdNewIdx.textContent = rowInfo.newIndex !== null ? rowInfo.newIndex : '-';
      tr.appendChild(tdNewIdx);

      // Render data cells
      cellVals.forEach(({ col, oldValue, newValue, cellDiff }) => {
        const td = document.createElement('td');

        if (cellDiff) {
          // Cell value changed
          td.className = 'cell-modified';
          td.innerHTML = `
      <div class="cell-value-change">
        <span class="old-value">${this.formatValue(cellDiff.oldValue)}</span>
        <span class="value-separator">→</span>
        <span class="new-value">${this.formatValue(cellDiff.newValue)}</span>
      </div>
    `;
        } else if (col.type === 'added') {
          // Column was added
          td.className = 'cell-added';
          td.innerHTML = this.formatValue(newValue);
        } else if (col.type === 'deleted') {
          // Column was deleted
          td.className = 'cell-deleted';
          td.innerHTML = this.formatValue(oldValue);
        } else if (rowType === 'deleted') {
          // Row was deleted
          td.className = 'cell-deleted';
          td.innerHTML = this.formatValue(oldValue);
        } else if (rowType === 'added') {
          // Row was added
          td.className = 'cell-added';
          td.innerHTML = this.formatValue(newValue);
        } else {
          // Cell unchanged
          td.className = 'cell-unchanged';
          td.innerHTML = this.formatValue(newValue || oldValue);
        }

        // Blank columns render narrow (see styles.css)
        if (col.header === '(Blank Column)') {
          td.classList.add('blank-column-cell');
        }

        // Tooltip data lives in dataset attributes; a single delegated
        // listener on the table reads them (no per-cell listeners).
        td.dataset.header = col.header;
        if (col.oldCol && rowInfo.oldIndex) td.dataset.oldCell = `${col.oldCol}${rowInfo.oldIndex}`;
        if (col.newCol && rowInfo.newIndex) td.dataset.newCell = `${col.newCol}${rowInfo.newIndex}`;

        tr.appendChild(td);
      });

      tbody.appendChild(tr);
    });

    return tbody;
  }

  /**
   * getAllRows(sheetDiff, keyColumn)
   * INTERLEAVED SORTING
   *
   * Build complete row list with proper matching and sorting:
   * 1. Match rows by key column value
   * 2. Handle blank key columns (match by position + content)
   * 3. Sort with interleaved logic:
   *    - Matched/Added rows: Follow new file order
   *    - Deleted rows: Insert before next new row position based on old row position
   *
   * Sorting Algorithm:
   * - Matched/Added → sortKey = newIndex
   * - Deleted → sortKey = (next new row's old position) - 0.5
   *   This ensures deleted rows appear immediately before the new row at the same position
   *
   * @param {Object} sheetDiff - Comparison results with oldData and newData
   * @param {string} keyColumn - Column letter used for matching (e.g. 'A', 'B')
   * @returns {Array<Object>} Sorted array of row objects with { key, oldRow, oldIndex, newRow, newIndex }
   */
  getAllRows(sheetDiff, keyColumn = 'A') {
    const rowMap = new Map();
    const headerRowA = sheetDiff.headerRowA || 1;
    const headerRowB = sheetDiff.headerRowB || 1;

    // The key column can sit at a different letter in each file:
    // old rows are read with file A's letter, new rows with file B's.
    // A plain string is still accepted and used for both sides.
    const keyColA = keyColumn && typeof keyColumn === 'object' ? keyColumn.colA || 'A' : keyColumn || 'A';
    const keyColB = keyColumn && typeof keyColumn === 'object' ? keyColumn.colB || keyColA : keyColA;

    const oldDataRows = sheetDiff.oldData.slice(1); // Exclude header row
    const newDataRows = sheetDiff.newData.slice(1); // Exclude header row

    // ====================================
    // Phase 1: Process Old File Rows
    // ====================================
    // Duplicate keys get one map slot per occurrence (slot key = the
    // key value for the 1st occurrence, key + separator + n for the
    // n-th), so a repeated key can no longer overwrite its twin and
    // silently drop a row from the table. Phase 2 fills the slots in
    // the same order, pairing 1st with 1st, 2nd with 2nd, and so on.
    const oldKeyCounts = new Map();
    oldDataRows.forEach((row, index) => {
      const keyValue = String(row[keyColA] || '').trim();
      const excelRowNumber = headerRowA + 1 + index; // Convert to Excel row number

      if (keyValue) {
        // Non-blank key: one slot per occurrence of the value
        const n = (oldKeyCounts.get(keyValue) || 0) + 1;
        oldKeyCounts.set(keyValue, n);
        const slotKey = n === 1 ? keyValue : `${keyValue}\u0001${n}`;
        rowMap.set(slotKey, {
          key: keyValue,
          originalKey: keyValue,
          oldRow: row,
          oldIndex: excelRowNumber,
          newRow: null,
          newIndex: null,
        });
      } else {
        // Blank key: Use position-based unique key
        const uniqueKey = `__blank_old_${excelRowNumber}`;
        rowMap.set(uniqueKey, {
          key: `(empty)`,
          originalKey: null,
          oldRow: row,
          oldIndex: excelRowNumber,
          newRow: null,
          newIndex: null,
          isBlankKey: true,
        });
      }
    });

    // ====================================
    // Phase 2: Process New File Rows
    // ====================================
    const newKeyCounts = new Map();
    newDataRows.forEach((row, index) => {
      const keyValue = String(row[keyColB] || '').trim();
      const excelRowNumber = headerRowB + 1 + index;

      if (keyValue) {
        // Non-blank key: fill this occurrence's slot (see Phase 1), or
        // create the slot as an added row when the old file has fewer
        // occurrences of this key
        const n = (newKeyCounts.get(keyValue) || 0) + 1;
        newKeyCounts.set(keyValue, n);
        const slotKey = n === 1 ? keyValue : `${keyValue}\u0001${n}`;
        if (rowMap.has(slotKey)) {
          const existing = rowMap.get(slotKey);
          existing.newRow = row;
          existing.newIndex = excelRowNumber;
        } else {
          rowMap.set(slotKey, {
            key: keyValue,
            originalKey: keyValue,
            oldRow: null,
            oldIndex: null,
            newRow: row,
            newIndex: excelRowNumber,
          });
        }
      } else {
        // Blank key: Try to match by position + content
        const positionKey = `__blank_old_${excelRowNumber}`;

        if (rowMap.has(positionKey)) {
          const existing = rowMap.get(positionKey);
          const allColumnsMatch = this.areRowsIdentical(existing.oldRow, row);

          if (allColumnsMatch) {
            // Content matches: Treat as matched row
            existing.newRow = row;
            existing.newIndex = excelRowNumber;
          } else {
            // Content differs: Treat as separate added row
            const newKey = `__blank_new_${excelRowNumber}`;
            rowMap.set(newKey, {
              key: `(empty)`,
              originalKey: null,
              oldRow: null,
              oldIndex: null,
              newRow: row,
              newIndex: excelRowNumber,
              isBlankKey: true,
            });
          }
        } else {
          // No matching position in old file: Treat as added row
          const newKey = `__blank_new_${excelRowNumber}`;
          rowMap.set(newKey, {
            key: `(empty)`,
            originalKey: null,
            oldRow: null,
            oldIndex: null,
            newRow: row,
            newIndex: excelRowNumber,
            isBlankKey: true,
          });
        }
      }
    });

    const rows = Array.from(rowMap.values());

    console.log('📊 Total rows before sorting:', rows.length);
    console.log('📊 Deleted rows:', rows.filter((r) => r.oldIndex && !r.newIndex).length);
    console.log('📊 Added rows:', rows.filter((r) => !r.oldIndex && r.newIndex).length);
    console.log('📊 Matched rows:', rows.filter((r) => r.oldIndex && r.newIndex).length);

    // ====================================
    // Phase 3: Interleaved Sorting
    // ====================================
    // Precompute each row's display position ONCE, then sort on the cached
    // key. The old comparator recomputed the position inside every
    // comparison, and each computation re-filtered and re-sorted the whole
    // row list, which made large sheets hang.
    const typePriority = {
      deleted: 0,
      matched: 1,
      added: 2,
      unknown: 3,
    };

    const getRowType = (row) => {
      if (row.oldIndex !== null && row.newIndex !== null) return 'matched';
      if (row.oldIndex === null && row.newIndex !== null) return 'added';
      if (row.oldIndex !== null && row.newIndex === null) return 'deleted';
      return 'unknown';
    };

    // Matched rows in OLD-file order: a deleted row belongs next to its
    // old-file neighbours, so its anchor is the first surviving row that
    // followed it in the old file (or the last one that preceded it).
    // Searching in new-file order instead picks whichever survivor moved
    // earliest in the new file, which teleports deleted rows to unrelated
    // places whenever rows were reordered.
    const matchedByOld = rows
      .filter((r) => r.oldIndex !== null && r.newIndex !== null)
      .sort((a, b) => a.oldIndex - b.oldIndex);

    const allNewIndexes = rows.filter((r) => r.newIndex !== null).map((r) => r.newIndex);
    const maxNewIndex = allNewIndexes.length ? Math.max(...allNewIndexes) : 0;

    rows.forEach((row) => {
      const type = getRowType(row);
      row._rowType = type;

      if (type === 'matched' || type === 'added') {
        // Matched/Added: Use newIndex directly (scaled up)
        row._sortKey = row.newIndex * 1000;
      } else if (type === 'deleted') {
        // Deleted: place just before its immediate old-file successor;
        // if it has none, just after its immediate old-file predecessor
        // (the last surviving row in old-file order); if no row survived
        // at all, append at the end. Deleted rows sharing an anchor keep
        // their old-file order via the tie-breaker below.
        const next = matchedByOld.find((r) => r.oldIndex > row.oldIndex);
        if (next) {
          row._sortKey = next.newIndex * 1000 - 500;
        } else {
          const prev = matchedByOld[matchedByOld.length - 1];
          row._sortKey = prev ? prev.newIndex * 1000 + 500 : (maxNewIndex + 1) * 1000;
        }
      } else {
        row._sortKey = Infinity;
      }
    });

    rows.sort((a, b) => {
      if (a._sortKey !== b._sortKey) {
        return a._sortKey - b._sortKey;
      }

      // Tie-breaker: deleted first, then matched, then added; rows of
      // the same type sharing an anchor keep their old-file order
      const byType = typePriority[a._rowType] - typePriority[b._rowType];
      if (byType !== 0) return byType;
      return (a.oldIndex || 0) - (b.oldIndex || 0) || (a.newIndex || 0) - (b.newIndex || 0);
    });

    console.log('✅ Rows sorted with interleaved deleted rows');

    return rows;
  }

  /**
   * areRowsIdentical(row1, row2)
   * Check if two rows have identical content across all columns
   * Used for matching blank-key rows by content
   *
   * @param {Object} row1 - First row data
   * @param {Object} row2 - Second row data
   * @returns {boolean} True if all cell values match
   */
  areRowsIdentical(row1, row2) {
    if (!row1 || !row2) return false;

    const allKeys = new Set([...Object.keys(row1), ...Object.keys(row2)]);

    for (const key of allKeys) {
      const val1 = this.normalizeValue(row1[key]);
      const val2 = this.normalizeValue(row2[key]);

      if (val1 !== val2) {
        return false;
      }
    }

    return true;
  }

  /**
   * normalizeValue(cell)
   * Normalize cell value for comparison
   * Removes invisible characters and trims whitespace
   *
   * @param {any} cell - Cell value
   * @returns {string} Normalized string value
   */
  normalizeValue(cell) {
    if (cell === null || cell === undefined) {
      return '';
    }

    let value = String(cell);
    value = value.replace(/[\u200B-\u200D\uFEFF]/g, ''); // Remove zero-width chars
    value = value.trim();

    return value;
  }

  /**
   * buildRowChangeMap(rowChanges)
   * Build Map for quick lookup of row changes by row key
   *
   * @param {Array<Object>} rowChanges - Array of row changes from DiffEngine
   * @returns {Map} Map of rowKey -> change object
   */
  buildRowChangeMap(rowChanges) {
    const map = new Map();
    rowChanges.forEach((change) => {
      map.set(change.rowKey, change);
    });
    return map;
  }

  /**
   * buildCellChangeMap(differences)
   * Build Map for quick lookup of cell changes by row-header key
   *
   * @param {Array<Object>} differences - Array of cell differences from DiffEngine
   * @returns {Map} Map of "rowIndex-headerName" -> diff object
   */
  buildCellChangeMap(differences) {
    const map = new Map();
    differences.forEach((diff) => {
      // The header part is normalized (trimmed, lowercased): the engine
      // records file A's header string, while the unified column list
      // displays file B's, and the two can differ in case. The body
      // builders normalize their lookup keys the same way.
      const key = `${diff.row}-${String(diff.header || '').trim().toLowerCase()}`;
      map.set(key, diff);
    });
    return map;
  }

  /**
   * formatValue(value)
   * Format cell value for display
   * Shows "Blank" for null/undefined/empty values
   *
   * @param {any} value - Cell value
   * @returns {string} Formatted HTML string
   */
  formatValue(value) {
    if (value === null || value === undefined || value === '') {
      return '<em class="empty-cell">Blank</em>';
    }
    return String(value);
  }

  /**
   * setupChangeNavigation()
   * Setup keyboard shortcuts and button handlers for change navigation
   * Keyboard: Right arrow = next, Left arrow = previous
   */
  setupChangeNavigation() {
    const prevBtn = document.getElementById('prevChangeBtn');
    const nextBtn = document.getElementById('nextChangeBtn');

    if (prevBtn) {
      prevBtn.onclick = () => this.navigateToChange('prev');
    }

    if (nextBtn) {
      nextBtn.onclick = () => this.navigateToChange('next');
    }

    this.setupKeyboardShortcuts();
  }

  /**
   * setupKeyboardShortcuts()
   * Setup keyboard event listeners for change navigation
   * Left/Right arrows = previous/next changed ROW (default)
   * Shift + Left/Right arrows = previous/next changed CELL
   */
  setupKeyboardShortcuts() {
    if (this.keyboardHandler) {
      document.removeEventListener('keydown', this.keyboardHandler);
    }

    this.keyboardHandler = (e) => {
      // Let form fields keep their native arrow-key behavior (typing,
      // stepping a number input, changing a select). A checkbox or
      // radio does nothing with arrow keys, so navigation still
      // applies while one is focused: without this, the arrows went
      // dead right after using the "Show all rows" toggle switch.
      const target = e.target;
      const tag = target.tagName;
      const isFormField =
        tag === 'TEXTAREA' ||
        tag === 'SELECT' ||
        (tag === 'INPUT' && target.type !== 'checkbox' && target.type !== 'radio');
      if (isFormField) return;

      const key = e.key.toLowerCase();
      const mode = e.shiftKey ? 'cell' : 'row';

      if (key === 'arrowleft') {
        e.preventDefault();
        this.navigateToChange('prev', mode);
      } else if (key === 'arrowright') {
        e.preventDefault();
        this.navigateToChange('next', mode);
      }
    };

    document.addEventListener('keydown', this.keyboardHandler);
  }

  /**
   * collectChangedCells()
   * Kept as a compatibility alias; collection now builds both the row
   * list and the cell list in collectChanges()
   */
  collectChangedCells() {
    this.collectChanges();
  }

  /**
   * collectChanges()
   * Collect changed rows and cells for navigation.
   *
   * Rules (decided 2026-12-12):
   * - Arrow keys walk changed ROWS; Shift + arrows walk individual cells.
   * - In a matched row, only cell-modified cells count. A cell that only
   *   differs because its whole column was added/deleted does NOT make the
   *   row a navigation stop (unless the row is otherwise changed).
   * - In an added/deleted row, navigation lands on the first NON-BLANK
   *   cell of the row, not the first cell.
   */
  collectChanges() {
    this.changedCells = [];
    this.changedRows = [];
    this.currentChangeIndex = -1;
    this.currentRowIndex = -1;
    this.navMode = 'row';

    const table = document.querySelector('#unifiedTableContainer .diff-table');
    if (!table) {
      this.updateNavigationUI();
      return;
    }

    const tbody = table.querySelector('tbody');
    if (!tbody) {
      this.updateNavigationUI();
      return;
    }

    tbody.querySelectorAll('tr').forEach((row) => {
      const rowType =
        row.dataset.rowType ||
        (row.classList.contains('row-added')
          ? 'added'
          : row.classList.contains('row-deleted')
            ? 'deleted'
            : 'matched');

      const cells = Array.from(
        row.querySelectorAll('td.cell-modified, td.cell-added, td.cell-deleted')
      );

      // In a matched row, ignore cells whose only difference is an
      // added/deleted column
      const problemCells =
        rowType === 'matched'
          ? cells.filter((cell) => cell.classList.contains('cell-modified'))
          : cells;

      if (problemCells.length === 0) return;

      // Landing cell: first non-blank problem cell for added/deleted rows,
      // leftmost modified cell for matched rows
      let firstCell = problemCells[0];
      if (rowType === 'added' || rowType === 'deleted') {
        firstCell = problemCells.find((cell) => !cell.querySelector('.empty-cell')) || problemCells[0];
      }

      this.changedRows.push({ row, cell: firstCell, cells: problemCells });
      problemCells.forEach((cell) => {
        this.changedCells.push({ row, cell });
      });
    });

    this.updateNavigationUI();
  }

  /**
   * navigateToChange(direction, mode)
   * Navigate to the next or previous changed row (default) or cell
   * (Shift + arrows). The row and cell positions are kept in sync, so switching
   * modes continues from the current row.
   *
   * @param {string} direction - 'next' or 'prev'
   * @param {string} mode - 'row' (default) or 'cell'
   */
  navigateToChange(direction, mode = 'row') {
    const list = mode === 'cell' ? this.changedCells : this.changedRows;
    if (list.length === 0) return;

    this.navMode = mode;

    if (mode === 'cell') {
      if (direction === 'next') {
        this.currentChangeIndex = (this.currentChangeIndex + 1) % list.length;
      } else if (this.currentChangeIndex < 0) {
        // From the no-selection state (-1), prev goes to the LAST
        // change; the plain wrap formula would land one short
        this.currentChangeIndex = list.length - 1;
      } else {
        this.currentChangeIndex = (this.currentChangeIndex - 1 + list.length) % list.length;
      }

      const rowIdx = this.changedRows.findIndex((r) => r.row === list[this.currentChangeIndex].row);
      if (rowIdx >= 0) this.currentRowIndex = rowIdx;
    } else {
      if (direction === 'next') {
        this.currentRowIndex = (this.currentRowIndex + 1) % list.length;
      } else if (this.currentRowIndex < 0) {
        // Same no-selection case as above
        this.currentRowIndex = list.length - 1;
      } else {
        this.currentRowIndex = (this.currentRowIndex - 1 + list.length) % list.length;
      }

      const target = list[this.currentRowIndex];
      const cellIdx = this.changedCells.findIndex((c) => c.row === target.row && c.cell === target.cell);
      if (cellIdx >= 0) this.currentChangeIndex = cellIdx;
    }

    this.updateNavigationUI();
    this.scrollToChange();
  }

  /**
   * scrollToChange(cellOverride)
   * Scroll to the currently selected change and highlight it temporarily.
   * Pass a cell to highlight that exact cell (used by click navigation).
   *
   * @param {HTMLElement} [cellOverride] - Cell to highlight instead of the current target
   */
  scrollToChange(cellOverride) {
    const target =
      this.navMode === 'cell'
        ? this.changedCells[this.currentChangeIndex]
        : this.changedRows[this.currentRowIndex];

    const cell = cellOverride || target?.cell;
    if (!cell) return;

    // Remove previous highlights
    document.querySelectorAll('.cell-highlighted').forEach((c) => {
      c.classList.remove('cell-highlighted');
    });

    // Highlight current cell
    cell.classList.add('cell-highlighted');

    // Scroll to cell
    cell.scrollIntoView({ behavior: 'smooth', block: 'center' });

    // Remove highlight after 2 seconds
    setTimeout(() => {
      cell.classList.remove('cell-highlighted');
    }, 2000);
  }

  /**
   * updateNavigationUI()
   * Update change counter display and button states.
   * The counter counts ROWS in row mode and CELLS in cell mode.
   */
  updateNavigationUI() {
    const counter = document.getElementById('changeCounter');
    const prevBtn = document.getElementById('prevChangeBtn');
    const nextBtn = document.getElementById('nextChangeBtn');

    if (!counter) return;

    const isCellMode = this.navMode === 'cell';
    const total = isCellMode ? this.changedCells.length : this.changedRows.length;
    const currentIdx = isCellMode ? this.currentChangeIndex : this.currentRowIndex;
    const current = currentIdx >= 0 ? currentIdx + 1 : 0;

    counter.textContent = `${current} / ${total}`;
    counter.title = isCellMode
      ? 'Changed cells (Shift + Left / Right arrows)'
      : 'Changed rows (Left / Right arrows, Shift for cells)';

    if (prevBtn && nextBtn) {
      const anyChanges = this.changedRows.length > 0 || this.changedCells.length > 0;
      prevBtn.disabled = !anyChanges;
      nextBtn.disabled = !anyChanges;
    }
  }

  /**
   * compareByRowPosition(sheetA, sheetB, headerRowA, headerRowB)
   * Compare sheets by row position (no key column matching)
   * Matches row N in file A with row N in file B
   *
   * @param {Array<Object>} sheetA - Data from first sheet
   * @param {Array<Object>} sheetB - Data from second sheet
   * @param {number} headerRowA - Header row number for sheet A
   * @param {number} headerRowB - Header row number for sheet B
   */
  compareByRowPosition(sheetA, sheetB, headerRowA, headerRowB, notice = null) {
    console.log('🔢 Comparing by row position...');

    const unifiedColumns = this.getUnifiedColumns({
      oldData: sheetA,
      newData: sheetB,
    });

    this.changedCells = [];

    const dataRowsA = sheetA.slice(1);
    const dataRowsB = sheetB.slice(1);

    const maxRows = Math.max(dataRowsA.length, dataRowsB.length);

    const differences = [];
    const rowChanges = [];

    // Compare rows by position
    for (let i = 0; i < maxRows; i++) {
      const rowA = dataRowsA[i] || {};
      const rowB = dataRowsB[i] || {};

      const excelRowA = headerRowA + 1 + i;
      const excelRowB = headerRowB + 1 + i;

      const rowExistsInA = i < dataRowsA.length;
      const rowExistsInB = i < dataRowsB.length;

      if (!rowExistsInA) {
        // Row only in B: Added
        rowChanges.push({
          rowKey: `position-${i}`,
          type: 'added',
          newRowIndex: excelRowB,
          row: rowB,
        });
      } else if (!rowExistsInB) {
        // Row only in A: Deleted
        rowChanges.push({
          rowKey: `position-${i}`,
          type: 'deleted',
          oldRowIndex: excelRowA,
          row: rowA,
        });
      } else {
        // Row in both: Compare cells
        unifiedColumns.forEach(({ header, oldCol, newCol }) => {
          const valueA = oldCol ? (rowA[oldCol] ?? '') : '';
          const valueB = newCol ? (rowB[newCol] ?? '') : '';

          const normalizedA = String(valueA).trim();
          const normalizedB = String(valueB).trim();

          if (normalizedA !== normalizedB) {
            differences.push({
              row: excelRowB,
              header: header,
              oldCol: oldCol,
              newCol: newCol,
              oldValue: valueA,
              newValue: valueB,
            });
          }
        });
      }
    }

    const singleSheetDiff = {
      sheetName: 'Position-based Comparison',
      differences: differences,
      rowChanges: rowChanges,
      columnChanges: [],
      oldData: sheetA,
      newData: sheetB,
      headerRowA: headerRowA,
      headerRowB: headerRowB,
      notice: notice,
    };

    this.renderUnifiedTableByPosition(singleSheetDiff, headerRowA, headerRowB);
  }

  /**
   * renderUnifiedTableByPosition(sheetDiff, headerRowA, headerRowB)
   * Render unified table for position-based comparison
   * Similar to renderUnifiedTable but uses position-based matching
   *
   * @param {Object} sheetDiff - Comparison results
   * @param {number} headerRowA - Header row number for sheet A
   * @param {number} headerRowB - Header row number for sheet B
   */
  renderUnifiedTableByPosition(sheetDiff, headerRowA, headerRowB) {
    const container = document.getElementById('unifiedTableContainer');
    if (!container) {
      console.error('unifiedTableContainer element not found');
      return;
    }

    // Remember this render so the "Show all rows" toggle can re-run it
    this.lastRender = { mode: 'position', sheetDiff, headerRowA, headerRowB };

    container.innerHTML = '';

    if (sheetDiff.notice) {
      const notice = document.createElement('div');
      notice.className = 'sheet-notice';
      notice.textContent = sheetDiff.notice;
      container.appendChild(notice);
    }

    const table = document.createElement('table');
    table.className = 'unified-table diff-table';

    const thead = this.buildUnifiedHeader(sheetDiff);
    table.appendChild(thead);

    const tbody = this.buildUnifiedBodyByPosition(sheetDiff, headerRowA, headerRowB);
    table.appendChild(tbody);

    const wrapper = document.createElement('div');
    wrapper.className = 'table-wrapper';
    wrapper.appendChild(table);

    container.appendChild(wrapper);
    this.applyColumnWidths(table);

    if (tbody.children.length === 0) {
      const msg = document.createElement('p');
      msg.className = 'no-changes-message';
      msg.textContent = this.showAllRows
        ? 'No data rows to display.'
        : 'No changed rows. Turn on "Show all rows" to see the full table.';
      container.appendChild(msg);
    }

    this.syncShowAllToggle();
    this.collectChanges();
    this.setupCellClickNavigation();
    this.setupTooltipDelegation();
  }

  /**
   * buildUnifiedBodyByPosition(sheetDiff, headerRowA, headerRowB)
   * Build table body for position-based comparison
   * Rows are matched by position (row 1 vs row 1, row 2 vs row 2, etc.)
   *
   * @param {Object} sheetDiff - Comparison results
   * @param {number} headerRowA - Header row number for sheet A
   * @param {number} headerRowB - Header row number for sheet B
   * @returns {HTMLElement} Table body element
   */
  buildUnifiedBodyByPosition(sheetDiff, headerRowA, headerRowB) {
    const tbody = document.createElement('tbody');
    const unifiedColumns = this.getUnifiedColumns(sheetDiff);
    const cellChanges = this.buildCellChangeMap(sheetDiff.differences);
    const rowChanges = this.buildRowChangeMap(sheetDiff.rowChanges);

    const dataRowsA = sheetDiff.oldData.slice(1);
    const dataRowsB = sheetDiff.newData.slice(1);
    const maxRows = Math.max(dataRowsA.length, dataRowsB.length);

    for (let i = 0; i < maxRows; i++) {
      const rowA = dataRowsA[i];
      const rowB = dataRowsB[i];

      const excelRowA = headerRowA + 1 + i;
      const excelRowB = headerRowB + 1 + i;

      const rowExistsInA = i < dataRowsA.length;
      const rowExistsInB = i < dataRowsB.length;

      const rowChange = rowChanges.get(`position-${i}`);

      // Compute cell values first (no DOM yet), so unchanged rows can be
      // skipped cheaply when "Show all rows" is off
      const cellVals = unifiedColumns.map((col) => {
        const oldValue = col.oldCol && rowA ? (rowA[col.oldCol] ?? null) : null;
        const newValue = col.newCol && rowB ? (rowB[col.newCol] ?? null) : null;
        const cellKey = `${excelRowB}-${String(col.header || '').trim().toLowerCase()}`;
        // Same guard as key mode: added/deleted rows take no cellDiff,
        // so a record belonging to another row can never leak in.
        const cellDiff = rowChange ? undefined : cellChanges.get(cellKey);
        return { col, oldValue, newValue, cellDiff };
      });

      // Same rule as key mode: a pure added/deleted-column difference
      // does not make a matched row "changed" for the Show-all filter.
      const rowChanged =
        !!rowChange ||
        cellVals.some(
          ({ col, oldValue, newValue }) =>
            col.type === 'normal' && (oldValue ?? '') !== (newValue ?? '')
        );

      if (!this.showAllRows && !rowChanged) continue;

      const tr = document.createElement('tr');

      // Apply row-level styling
      if (rowChange?.type === 'added') {
        tr.className = 'row-added';
      } else if (rowChange?.type === 'deleted') {
        tr.className = 'row-deleted';
      }
      tr.dataset.rowType = rowChange?.type || 'matched';

      // Old Index column
      const tdOldIdx = document.createElement('td');
      tdOldIdx.className = 'index-cell old-idx';
      tdOldIdx.textContent = rowExistsInA ? excelRowA : '-';
      tr.appendChild(tdOldIdx);

      // New Index column
      const tdNewIdx = document.createElement('td');
      tdNewIdx.className = 'index-cell new-idx';
      tdNewIdx.textContent = rowExistsInB ? excelRowB : '-';
      tr.appendChild(tdNewIdx);

      // Render data cells
      cellVals.forEach(({ col, oldValue, newValue, cellDiff }) => {
        const td = document.createElement('td');

        if (cellDiff) {
          // Cell value changed
          td.className = 'cell-modified';
          td.innerHTML = `
            <div class="cell-value-change">
              <span class="old-value">${this.formatValue(cellDiff.oldValue)}</span>
              <span class="value-separator">→</span>
              <span class="new-value">${this.formatValue(cellDiff.newValue)}</span>
            </div>
          `;
        } else if (col.type === 'added') {
          td.className = 'cell-added';
          td.innerHTML = this.formatValue(newValue);
        } else if (col.type === 'deleted') {
          td.className = 'cell-deleted';
          td.innerHTML = this.formatValue(oldValue);
        } else if (rowChange?.type === 'deleted') {
          td.className = 'cell-deleted';
          td.innerHTML = this.formatValue(oldValue);
        } else if (rowChange?.type === 'added') {
          td.className = 'cell-added';
          td.innerHTML = this.formatValue(newValue);
        } else {
          td.className = 'cell-unchanged';
          td.innerHTML = this.formatValue(newValue || oldValue);
        }

        // Blank columns render narrow (see styles.css)
        if (col.header === '(Blank Column)') {
          td.classList.add('blank-column-cell');
        }

        // Tooltip data lives in dataset attributes; a single delegated
        // listener on the table reads them (no per-cell listeners).
        td.dataset.header = col.header;
        if (col.oldCol && rowExistsInA) td.dataset.oldCell = `${col.oldCol}${excelRowA}`;
        if (col.newCol && rowExistsInB) td.dataset.newCell = `${col.newCol}${excelRowB}`;

        tr.appendChild(td);
      });

      tbody.appendChild(tr);
    }

    return tbody;
  }

  /**
   * setupTooltipDelegation()
   * One set of delegated listeners on the table shows the cell tooltip.
   *
   * The old implementation attached three listeners (mouseenter,
   * mousemove, mouseleave) to EVERY cell, and mousemove re-positioned the
   * tooltip on every pixel of movement even though the tooltip is anchored
   * above the cell and does not follow the cursor. That wasted work, plus
   * creating and destroying a tooltip element per cell entry, is what made
   * hovering lag, especially in Safari. Now the tooltip is positioned ONCE
   * when the pointer enters a cell, and no mousemove handler exists.
   */
  setupTooltipDelegation() {
    const table = document.querySelector('#unifiedTableContainer .diff-table');
    if (!table) return;

    table.addEventListener('mouseover', (e) => {
      const td = e.target.closest('td');
      if (!td || td === this.tooltipCell) return;
      this.showCellTooltip(td);
    });

    table.addEventListener('mouseout', (e) => {
      const td = e.target.closest('td');
      if (!td) return;
      // Still inside the same cell (moving between its child elements)
      if (e.relatedTarget && td.contains(e.relatedTarget)) return;
      this.hideCellTooltip();
    });

    // Touch devices: a tap also selects the cell for navigation, so show
    // the tooltip for the tapped cell as well
    table.addEventListener('click', (e) => {
      if (!('ontouchstart' in window)) return;
      const td = e.target.closest('td');
      if (td) this.showCellTooltip(td);
    });
  }

  /**
   * showCellTooltip(td)
   * Show the singleton tooltip above a cell, positioned once.
   * Cell position info is read from the cell's dataset attributes and set
   * as text content, never as HTML.
   *
   * @param {HTMLElement} td - Table cell element
   */
  showCellTooltip(td) {
    const header = td.dataset.header;
    if (!header) return;

    this.hideCellTooltip();
    this.tooltipCell = td;

    const tooltip = document.createElement('div');
    tooltip.className = 'cell-tooltip';

    const label = document.createElement('div');
    label.className = 'cell-tooltip-label';
    label.textContent = header;
    tooltip.appendChild(label);

    const addRefRow = (name, value) => {
      if (!value) return;
      const row = document.createElement('div');
      row.className = 'cell-tooltip-row';
      const nameSpan = document.createElement('span');
      nameSpan.textContent = name;
      const valueSpan = document.createElement('span');
      valueSpan.textContent = value;
      row.appendChild(nameSpan);
      row.appendChild(valueSpan);
      tooltip.appendChild(row);
    };

    addRefRow('Old:', td.dataset.oldCell);
    addRefRow('New:', td.dataset.newCell);

    document.body.appendChild(tooltip);
    this.tooltipEl = tooltip;

    // Position once, above the cell (centered). The stylesheet's
    // .cell-tooltip rule supplies position/transform; coordinates are in
    // document space, so the tooltip stays with the cell when scrolling.
    const rect = td.getBoundingClientRect();
    tooltip.style.left = `${rect.left + window.scrollX + rect.width / 2}px`;
    tooltip.style.top = `${rect.top + window.scrollY - 10}px`;
    tooltip.style.transform = 'translate(-50%, -100%)';
  }

  /**
   * hideCellTooltip()
   * Remove the singleton tooltip, if shown
   */
  hideCellTooltip() {
    if (this.tooltipEl) {
      this.tooltipEl.remove();
      this.tooltipEl = null;
    }
    this.tooltipCell = null;
  }
}

export default DiffViewer;
