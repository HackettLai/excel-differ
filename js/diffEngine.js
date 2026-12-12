/**
 * diffEngine.js
 * Excel comparison engine - core logic for comparing two Excel workbooks
 * Detects differences in sheets, rows, columns, and cell values
 */

/**
 * DiffEngine Class
 * Handles all comparison logic between two parsed Excel workbooks
 * Generates comprehensive diff results including added/deleted/modified sheets and cells
 */
/**
 * diffEngine.js - CORRECTED VERSION
 */

class DiffEngine {
  constructor() {
    this.results = {
      summary: {
        totalSheets: 0,
        modifiedSheets: 0,
        addedSheets: 0,
        deletedSheets: 0,
      },
      sheets: [],
    };
  }

  compare(dataA, dataB) {
    console.log('🔍 Starting comparison...', { dataA, dataB });

    if (!dataA || !dataB) {
      console.error('❌ Missing comparison data');
      return this.results;
    }

    const sheetsA = new Set(dataA.sheetNames || []);
    const sheetsB = new Set(dataB.sheetNames || []);
    const allSheets = new Set([...sheetsA, ...sheetsB]);

    allSheets.forEach((sheetName) => {
      const inA = sheetsA.has(sheetName);
      const inB = sheetsB.has(sheetName);

      let sheetResult = {
        sheetName: sheetName,
        status: 'unchanged',
        differences: [],
        rowChanges: [],
        columnChanges: [],
        oldData: [],
        newData: [],
      };

      if (inA && inB) {
        const sheetA = dataA.sheets[sheetName]?.data || [];
        const sheetB = dataB.sheets[sheetName]?.data || [];

        sheetResult = this.compareSheets(sheetA, sheetB);
        sheetResult.sheetName = sheetName;

        if (sheetResult.differences.length > 0 || sheetResult.rowChanges.length > 0 || sheetResult.columnChanges.length > 0) {
          sheetResult.status = 'modified';
          this.results.summary.modifiedSheets++;
        }
      } else if (inB && !inA) {
        sheetResult.status = 'added';
        sheetResult.newData = dataB.sheets[sheetName]?.data || [];
        this.results.summary.addedSheets++;
      } else if (inA && !inB) {
        sheetResult.status = 'deleted';
        sheetResult.oldData = dataA.sheets[sheetName]?.data || [];
        this.results.summary.deletedSheets++;
      }

      this.results.sheets.push(sheetResult);
    });

    this.results.summary.totalSheets = allSheets.size;

    console.log('✅ Comparison complete', this.results);
    return this.results;
  }

  /**
   * compareSheets(sheetA, sheetB, keyColumn, headerRowA, headerRowB)
   * Compares two sheets and identifies all differences
   * Detects column changes, row changes, and cell differences
   *
   * @param {Array<Object>} sheetA - Data from first sheet
   * @param {Array<Object>} sheetB - Data from second sheet
   * @param {string|Object} keyColumn - Key column letter, or { colA, colB } with each file's own letter when the key column sits at different positions in the two files
   * @param {number} headerRowA - Header row index for sheet A (1-based)
   * @param {number} headerRowB - Header row index for sheet B (1-based)
   * @returns {Object} Comparison results including differences, row changes, and column changes
   */
  compareSheets(sheetA, sheetB, keyColumn = null, headerRowA = 1, headerRowB = 1) {
    if (!sheetA || !sheetB) {
      return {
        differences: [],
        rowChanges: [],
        columnChanges: [],
        oldData: sheetA || [],
        newData: sheetB || [],
      };
    }

    // Make header names unique per sheet BEFORE any name-keyed matching.
    // Columns are matched by header name below (header maps keyed by
    // name), so a duplicate name, e.g. a merged header filled across two
    // columns, would overwrite its twin in those maps and silently drop
    // one column from the comparison. Suffixing repeats ("Name",
    // "Name (2)", ...) keeps every column addressable. The rule is
    // deterministic and idempotent, and both files go through it, so the
    // same logical column gets the same unique name on both sides. Only
    // the header row (index 0) is replaced, by a copy; data rows are
    // keyed by column letter and are never touched.
    const effA = sheetA.length > 0 ? [this.uniquifyHeaderRow(sheetA[0]), ...sheetA.slice(1)] : sheetA;
    const effB = sheetB.length > 0 ? [this.uniquifyHeaderRow(sheetB[0]), ...sheetB.slice(1)] : sheetB;

    const headerA = effA[0] || {};
    const headerB = effB[0] || {};

    const columnChanges = this.detectColumnChanges(effA, effB);

    // The key column is matched by header NAME, so it can sit at a
    // different letter in each file (e.g. "Email Address" in column G
    // of file A but column H of file B after a blank column was
    // inserted). Callers pass { colA, colB } with each file's own
    // letter; a plain string is still accepted and used for both.
    const keyColA = keyColumn && typeof keyColumn === 'object' ? keyColumn.colA : keyColumn;
    const keyColB = keyColumn && typeof keyColumn === 'object' ? keyColumn.colB || keyColumn.colA : keyColumn;

    const rowChanges = keyColumn ? this.detectRowChangesByKey(effA.slice(1), effB.slice(1), keyColA, keyColB, headerRowA, headerRowB) : this.detectRowChanges(effA, effB, headerRowA, headerRowB);

    const differences = keyColumn ? this.compareCellsByKey(effA.slice(1), effB.slice(1), keyColA, keyColB, headerA, headerB, headerRowA, headerRowB) : this.compareCells(effA, effB, headerRowA, headerRowB);

    return {
      differences: differences,
      rowChanges: rowChanges,
      columnChanges: columnChanges,
      oldData: effA,
      newData: effB,
    };
  }

  /**
   * uniquifyHeaderRow(headerRow)
   * Return a copy of a header row (object keyed by column letter) in
   * which duplicate header names are made unique by occurrence: the
   * first "Session Time" keeps its name, the second becomes
   * "Session Time (2)", the third "Session Time (3)", and so on.
   * Counting is case-insensitive and names are trimmed first; blank
   * headers stay blank. Applying it twice is a no-op.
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
   * detectRowChangesByKey(rowsA, rowsB, keyColumn, headerRowA, headerRowB)
   * Detects added and deleted rows using a specified key column for matching
   * Rows are matched by the value in the key column, not by position
   *
   * @param {Array<Object>} rowsA - Data rows from sheet A
   * @param {Array<Object>} rowsB - Data rows from sheet B
   * @param {string} keyColA - Key column letter in file A
   * @param {string} keyColB - Key column letter in file B
   * @param {number} headerRowA - Header row index for sheet A (1-based)
   * @param {number} headerRowB - Header row index for sheet B (1-based)
   * @returns {Array<Object>} Array of row changes
   */
  detectRowChangesByKey(rowsA, rowsB, keyColA, keyColB, headerRowA = 1, headerRowB = 1) {
    const changes = [];

    // Group rows by key value, keeping every occurrence in file order.
    // A plain key -> row map would let a duplicate key overwrite its
    // twin, silently dropping rows from the comparison; grouping keeps
    // them all, and occurrences pair up in order (1st with 1st, 2nd
    // with 2nd, ...). Only the unpaired extras are added/deleted.
    const mapA = this.groupRowsByKey(rowsA, headerRowA, (row) => {
      const keyValue = row[keyColA];
      return keyValue === undefined || keyValue === null || keyValue === '' ? null : String(keyValue).trim();
    });
    const mapB = this.groupRowsByKey(rowsB, headerRowB, (row) => {
      const keyValue = row[keyColB];
      return keyValue === undefined || keyValue === null || keyValue === '' ? null : String(keyValue).trim();
    });

    // Find added rows: occurrences in B beyond A's count for that key
    mapB.forEach((listB, key) => {
      const paired = mapA.has(key) ? mapA.get(key).length : 0;
      listB.forEach((data, i) => {
        if (i >= paired) {
          changes.push({
            rowKey: key,
            type: 'added',
            newRowIndex: data.index,
            row: data.row,
          });
        }
      });
    });

    // Find deleted rows: occurrences in A beyond B's count for that key
    mapA.forEach((listA, key) => {
      const paired = mapB.has(key) ? mapB.get(key).length : 0;
      listA.forEach((data, i) => {
        if (i >= paired) {
          changes.push({
            rowKey: key,
            type: 'deleted',
            oldRowIndex: data.index,
            row: data.row,
          });
        }
      });
    });

    console.log(`🔑 Detected ${changes.length} row changes using key columns ${keyColA} (A) / ${keyColB} (B)`);
    return changes;
  }

  /**
   * groupRowsByKey(rows, headerRow, keyFn)
   * Group rows by the key string keyFn returns, preserving file order
   * within each group. keyFn returns null for rows that take no part in
   * key matching (e.g. blank keys). Every row is kept: duplicates land
   * in the same group instead of overwriting each other.
   *
   * @param {Array<Object>} rows - Data rows (header row already excluded)
   * @param {number} headerRow - Header row number (1-based) for Excel row calculation
   * @param {Function} keyFn - (row) => key string, or null to skip the row
   * @returns {Map<string, Array<{row: Object, index: number}>>}
   */
  groupRowsByKey(rows, headerRow, keyFn) {
    const map = new Map();
    rows.forEach((row, index) => {
      const key = keyFn(row, index);
      if (key === null || key === undefined) return;
      if (!map.has(key)) map.set(key, []);
      map.get(key).push({
        row,
        index: headerRow + 1 + index, // Excel row number calculation
      });
    });
    return map;
  }

  /**
   * compareCellsByKey(rowsA, rowsB, keyColumn, headerA, headerB, headerRowA, headerRowB)
   * Compares cell values between matched rows using key column
   * Skips the key column itself and compares all other columns
   *
   * @param {Array<Object>} rowsA - Data rows from sheet A
   * @param {Array<Object>} rowsB - Data rows from sheet B
   * @param {string} keyColA - Key column letter in file A
   * @param {string} keyColB - Key column letter in file B
   * @param {Object} headerA - Header row from sheet A
   * @param {Object} headerB - Header row from sheet B
   * @param {number} headerRowA - Header row index for sheet A (1-based)
   * @param {number} headerRowB - Header row index for sheet B (1-based)
   * @returns {Array<Object>} Array of cell differences
   */
  compareCellsByKey(rowsA, rowsB, keyColA, keyColB, headerA, headerB, headerRowA = 1, headerRowB = 1) {
    const differences = [];

    // Build header mapping. Headers are matched case-insensitively (the
    // viewer already pairs columns that way): the maps are keyed by the
    // normalized name, and each entry keeps the file's original string
    // for reporting. Without this, a header that changed only in case
    // ("Email Address" vs "email address") silently skipped every cell
    // comparison in that column.
    const headerToOldCol = new Map();
    const headerToNewCol = new Map();

    Object.keys(headerA).forEach((col) => {
      const content = String(headerA[col] || '').trim();
      if (content) {
        headerToOldCol.set(content.toLowerCase(), { col, original: content });
      }
    });

    Object.keys(headerB).forEach((col) => {
      const content = String(headerB[col] || '').trim();
      if (content) {
        headerToNewCol.set(content.toLowerCase(), { col, original: content });
      }
    });

    // Normalize key column name for consistent comparison
    const normalizedKeyColumn = String(keyColA || '')
      .trim()
      .toLowerCase();

    // Group rows by key value (each file read with its own key column
    // letter), keeping duplicate keys in file order so they pair up
    // occurrence by occurrence instead of overwriting each other.
    const mapA = this.groupRowsByKey(rowsA, headerRowA, (row) => {
      const keyValue = row[keyColA];
      return keyValue === undefined || keyValue === null || keyValue === '' ? null : String(keyValue).trim();
    });
    const mapB = this.groupRowsByKey(rowsB, headerRowB, (row) => {
      const keyValue = row[keyColB];
      return keyValue === undefined || keyValue === null || keyValue === '' ? null : String(keyValue).trim();
    });

    // Compare cells for matching rows, pairing duplicate keys in order
    mapA.forEach((listA, key) => {
      if (!mapB.has(key)) return;
      const listB = mapB.get(key);
      const pairs = Math.min(listA.length, listB.length);

      for (let i = 0; i < pairs; i++) {
        const oldRowData = listA[i];
        const newRowData = listB[i];
        const oldRow = oldRowData.row;
        const newRow = newRowData.row;

        headerToOldCol.forEach((oldEntry, normalizedHeader) => {
          // Skip the key column from comparison
          if (normalizedHeader === normalizedKeyColumn) {
            return;
          }

          const newEntry = headerToNewCol.get(normalizedHeader);

          if (newEntry) {
            const oldVal = oldRow[oldEntry.col];
            const newVal = newRow[newEntry.col];

            if (oldVal !== newVal) {
              differences.push({
                row: oldRowData.index,
                header: oldEntry.original,
                oldCol: oldEntry.col,
                newCol: newEntry.col,
                oldValue: oldVal,
                newValue: newVal,
              });
            }
          }
        });
      }
    });

    console.log(`🔑 Found ${differences.length} cell differences using key columns ${keyColA} (A) / ${keyColB} (B)`);
    return differences;
  }

  /**
   * detectRowChanges(oldData, newData, headerRowA, headerRowB)
   * Detects added and deleted rows when no key column is specified
   * Matches rows by position or first column value
   *
   * @param {Array<Object>} oldData - Data from sheet A
   * @param {Array<Object>} newData - Data from sheet B
   * @param {number} headerRowA - Header row index for sheet A (1-based)
   * @param {number} headerRowB - Header row index for sheet B (1-based)
   * @returns {Array<Object>} Array of row changes
   */
  detectRowChanges(oldData, newData, headerRowA = 1, headerRowB = 1) {
    const changes = [];

    if (!oldData || !newData) return changes;

    const oldRows = oldData.slice(1);
    const newRows = newData.slice(1);

    // Grouped by column-A value like the key path: duplicates pair up
    // in order instead of overwriting each other.
    const oldRowMap = this.groupRowsByKey(oldRows, headerRowA, (row, index) => String(row.A || '').trim() || `old-${index}`);
    const newRowMap = this.groupRowsByKey(newRows, headerRowB, (row, index) => String(row.A || '').trim() || `new-${index}`);

    newRowMap.forEach((listB, key) => {
      const paired = oldRowMap.has(key) ? oldRowMap.get(key).length : 0;
      listB.forEach((data, i) => {
        if (i >= paired) {
          changes.push({
            rowKey: key,
            type: 'added',
            newRowIndex: data.index,
            row: data.row,
          });
        }
      });
    });

    oldRowMap.forEach((listA, key) => {
      const paired = newRowMap.has(key) ? newRowMap.get(key).length : 0;
      listA.forEach((data, i) => {
        if (i >= paired) {
          changes.push({
            rowKey: key,
            type: 'deleted',
            oldRowIndex: data.index,
            row: data.row,
          });
        }
      });
    });

    return changes;
  }

  /**
   * compareCells(oldData, newData, headerRowA, headerRowB)
   * Compares cell values between matched rows when no key column is specified
   * Matches rows by position or first column value
   *
   * @param {Array<Object>} oldData - Data from sheet A
   * @param {Array<Object>} newData - Data from sheet B
   * @param {number} headerRowA - Header row index for sheet A (1-based)
   * @param {number} headerRowB - Header row index for sheet B (1-based)
   * @returns {Array<Object>} Array of cell differences
   */
  compareCells(oldData, newData, headerRowA = 1, headerRowB = 1) {
    const differences = [];

    if (!oldData || !newData) return differences;

    const oldHeaders = oldData[0] || {};
    const newHeaders = newData[0] || {};

    // Header matching is case-insensitive, as in compareCellsByKey
    const headerToOldCol = new Map();
    const headerToNewCol = new Map();

    Object.keys(oldHeaders).forEach((col) => {
      const content = String(oldHeaders[col] || '').trim();
      if (content) {
        headerToOldCol.set(content.toLowerCase(), { col, original: content });
      }
    });

    Object.keys(newHeaders).forEach((col) => {
      const content = String(newHeaders[col] || '').trim();
      if (content) {
        headerToNewCol.set(content.toLowerCase(), { col, original: content });
      }
    });

    const oldRows = oldData.slice(1);
    const newRows = newData.slice(1);

    const oldRowMap = this.groupRowsByKey(oldRows, headerRowA, (row, index) => String(row.A || '').trim() || `old-${index}`);
    const newRowMap = this.groupRowsByKey(newRows, headerRowB, (row, index) => String(row.A || '').trim() || `new-${index}`);

    oldRowMap.forEach((listA, key) => {
      if (!newRowMap.has(key)) return;
      const listB = newRowMap.get(key);
      const pairs = Math.min(listA.length, listB.length);

      for (let i = 0; i < pairs; i++) {
        const oldRowData = listA[i];
        const newRowData = listB[i];
        const oldRow = oldRowData.row;
        const newRow = newRowData.row;

        headerToOldCol.forEach((oldEntry, normalizedHeader) => {
          const newEntry = headerToNewCol.get(normalizedHeader);

          if (newEntry) {
            const oldVal = oldRow[oldEntry.col];
            const newVal = newRow[newEntry.col];

            if (oldVal !== newVal) {
              differences.push({
                row: oldRowData.index,
                header: oldEntry.original,
                oldCol: oldEntry.col,
                newCol: newEntry.col,
                oldValue: oldVal,
                newValue: newVal,
              });
            }
          }
        });
      }
    });

    return differences;
  }

  /**
   * detectColumnChanges(oldData, newData)
   * Detects added and deleted columns between two sheets
   *
   * @param {Array<Object>} oldData - Data from sheet A
   * @param {Array<Object>} newData - Data from sheet B
   * @returns {Array<Object>} Array of column changes
   */
  detectColumnChanges(oldData, newData) {
    if (!oldData || !newData || oldData.length === 0 || newData.length === 0) {
      return [];
    }

    const oldHeaders = oldData[0];
    const newHeaders = newData[0];

    // Membership is tested on normalized names (trimmed, lowercased) so
    // a header that changed only in case is not reported as a deleted
    // plus an added column; the reported header keeps its original case.
    const oldHeaderSet = new Set();
    const newHeaderSet = new Set();

    Object.values(oldHeaders).forEach((val) => {
      const content = String(val || '').trim();
      if (content) oldHeaderSet.add(content.toLowerCase());
    });

    Object.values(newHeaders).forEach((val) => {
      const content = String(val || '').trim();
      if (content) newHeaderSet.add(content.toLowerCase());
    });

    const changes = [];
    const oldCols = Object.keys(oldHeaders);
    const newCols = Object.keys(newHeaders);

    newCols.forEach((col) => {
      const newContent = String(newHeaders[col] || '').trim();

      if (newContent) {
        if (!oldHeaderSet.has(newContent.toLowerCase())) {
          changes.push({
            column: col,
            type: 'added',
            header: newContent,
          });
        }
      } else {
        if (!oldCols.includes(col)) {
          changes.push({
            column: col,
            type: 'added',
            header: '(Blank Column)',
          });
        }
      }
    });

    oldCols.forEach((col) => {
      const oldContent = String(oldHeaders[col] || '').trim();

      if (oldContent) {
        if (!newHeaderSet.has(oldContent.toLowerCase())) {
          changes.push({
            column: col,
            type: 'deleted',
            header: oldContent,
          });
        }
      } else {
        if (!newCols.includes(col)) {
          changes.push({
            column: col,
            type: 'deleted',
            header: '(Blank Column)',
          });
        }
      }
    });

    return changes;
  }
}

export default DiffEngine;
