const VERSION = "V3.6.1"
const TIME_LIMIT_MS = 25 * 60 * 1000; // 25 minutes — leave 5 min buffer before the 30 min hard limit
const BATCH_SIZE = 5000;

// Central definition of item types — drives categories, parameters, and sanity checks.
const ITEM_TYPES = [
  { label: 'fashion'       },
  { label: 'accessory'     },
  { label: 'flat'          },
  { label: 'vertical'      },
  { label: 'semi-vertical' },
  { label: 'other'         },
];

function assignPartialKPIsAndCreateSheet() {
  const startTime = new Date();
  const props = PropertiesService.getScriptProperties();
  const completedStep = parseInt(props.getProperty('progress_step') || '-1', 10);

  const steps = [
    { name: 'setupPartialKpiColumn', fn: () => setupPartialKpiColumn(startTime) },
    { name: 'inferToolForInterventions', fn: () => inferToolForInterventions(startTime) },
    { name: 'setupColumnsWithFormulas', fn: () => { setupColumnsWithFormulas(); return true; } },
    { name: 'createPartialKPIsSheet', fn: () => { createPartialKPIsSheet(); return true; } },
  ];

  for (let i = 0; i < steps.length; i++) {
    if (i <= completedStep) continue; // skip already-completed steps

    const finished = steps[i].fn();
    if (!finished) {
      // step asked to pause — save which step we're in and bail out
      props.setProperty('progress_step', String(i - 1));
      throw new Error(`Timed out during step '${steps[i].name}'. Progress saved — re-run to continue.`);
    }
    props.setProperty('progress_step', String(i));
  }

  // All steps done — clean up
  resetProgress();
  SpreadsheetApp.getActiveSpreadsheet().toast('All partial-KPI steps completed!', 'Done');
}

function resetProgress() {
  const props = PropertiesService.getScriptProperties();
  props.deleteProperty('progress_step');
  props.deleteProperty('progress_row');
}

function setupPartialKpiColumn(startTime) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName('Events');

  if (!sheet) {
    throw new Error('Events sheet not found');
  }

  const lastRow = sheet.getLastRow();

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const columnIndices = {};
  for (let i = 0; i < headers.length; i++) {
    columnIndices[headers[i]] = i + 1;
  }

  const requestPolicyCol = columnIndices['request_policy'] || getColumnByAlias('request_policy');
  const numberPickAttemptsCol = columnIndices['number_of_pick_attempts'] || getColumnByAlias('number_of_pick_attempts');
  const numberScanningActionsCol = columnIndices['number_of_scanning_actions'] || getColumnByAlias('number_of_scanning_actions');
  const wasHildaFromEventsCol = columnIndices['was_hilda_from_events'];
  const numberOfHildasCol = columnIndices['number_of_hildas'];

  // Check if was_hilda_from_events column exists
  if (!wasHildaFromEventsCol) {
    SpreadsheetApp.getUi().alert("Cannot find 'was_hilda_from_events' column. Run 'ALL - Add new BQ fields' script");
    throw new Error("Cannot find 'was_hilda_from_events' column");
  }

  const stateCol = columnIndices['state'] || getColumnByAlias('state');
  const lastExceptionCol = columnIndices['last_exception'] || getColumnByAlias('last_exception');
  const excludedCol = columnIndices['excluded'];
  const componentCol = columnIndices['component'];

  // Resolve target column ONCE, before the loop
  const kpiSplitCol = getOrCreateColumnByAlias('kpi_split_category');

  if (lastRow <= 1) return true; // nothing to do

  const props = PropertiesService.getScriptProperties();
  const resumeRow = parseInt(props.getProperty('progress_row') || '0', 10);

  const dataRange = sheet.getRange(2, 1, lastRow - 1, sheet.getLastColumn());
  const data = dataRange.getValues();

  let results = [];

  for (let i = resumeRow; i < data.length; i++) {
    const row = data[i];

    const requestPolicy = row[requestPolicyCol - 1];
    const numberPickAttempts = row[numberPickAttemptsCol - 1];
    const numberScanningActions = row[numberScanningActionsCol - 1];
    const wasHildaFromEvents = row[wasHildaFromEventsCol - 1];
    const numberOfHildas = row[numberOfHildasCol - 1];
    const hadHilda = wasHildaFromEvents || numberOfHildas > 0;
    const state = row[stateCol - 1];
    const lastException = row[lastExceptionCol - 1];
    const excluded = row[excludedCol - 1];
    const component = row[componentCol - 1];

    let kpiSplitCategory = '';

    if (state === 'UNAVAILABLE') {
      kpiSplitCategory = 'unavailable';
    } else if (component === 'jogged') {
      // needs to be before excluded, as joggings are sometimes excluded in reports to get interventions
      // right in the summary
      kpiSplitCategory = 'jogging';
    } else if (component === 'bin-release-failed') {
      kpiSplitCategory = 'bin_release_failed_hilda';
    } else if (component === 'pocket sorter error') {
      kpiSplitCategory = 'pocket_sorter_error';
    } else if (excluded) {
      kpiSplitCategory = 'excluded';
    } else if (requestPolicy === 'success' && numberPickAttempts === 1 && numberScanningActions < 4 && !hadHilda) {
      kpiSplitCategory = 'happy-path';
    } else if (requestPolicy === 'success' && numberPickAttempts > 1 && numberScanningActions < 4 && !hadHilda) {
      kpiSplitCategory = 'extra-pick-attempts';
    } else if (requestPolicy === 'success' && numberPickAttempts === 1 && numberScanningActions >= 4 && !hadHilda) {
      kpiSplitCategory = 'extra-scanning-actions';
    } else if (requestPolicy === 'success' && numberPickAttempts === 1 && numberScanningActions < 4 && hadHilda) {
      kpiSplitCategory = 'with-hilda';
    } else if (state === 'WAITING_FOR_REQUEST') {
      kpiSplitCategory = 'replacing-bin';
    } else if (state === 'WAITING_FOR_OPERATOR') {
      kpiSplitCategory = 'intervention';
    } else if (lastException === 'PICKING_INTERRUPTED') {
      kpiSplitCategory = 'picking-interrupted';
    } else if (requestPolicy === 'rejection' && lastException === 'MANUAL_REJECTION') {
      kpiSplitCategory = 'upfront_manual_rejection';
    } else if (requestPolicy === 'rejection' && lastException === 'SCAN_NO_BARCODES') {
      kpiSplitCategory = 'rejection-scan-no-barcodes';
    } else if (requestPolicy === 'rejection' && lastException === 'ITEM_TOO_LONG_TO_PLACE_SAFELY') {
      kpiSplitCategory = 'rejection-item-too-long';
    } else if (requestPolicy === 'rejection') {
      kpiSplitCategory = 'rejection';
    } else if (requestPolicy === 'fatal') {
      kpiSplitCategory = 'fatal';
    } else if (requestPolicy === 'empty source') {
      kpiSplitCategory = 'bin_release_HILDA';
    } else if (requestPolicy === 'success') {
      kpiSplitCategory = 'other-success';
    } else {
      kpiSplitCategory = 'other';
    }

    results.push([kpiSplitCategory]);

    // Flush batch
    if (results.length >= BATCH_SIZE) {
      const batchStart = i - results.length + 1; // index into data[]
      sheet.getRange(batchStart + 2, kpiSplitCol, results.length, 1).setValues(results);
      results = [];

      // Check elapsed time
      if (new Date() - startTime > TIME_LIMIT_MS) {
        const nextRow = i + 1;
        props.setProperty('progress_row', String(nextRow));
        spreadsheet.toast(
          'Pausing — processed ' + nextRow + ' of ' + data.length + ' rows. Re-run to continue.',
          'Progress saved',
          10
        );
        return false; // signal: not finished
      }
    }
  }

  // Write remaining rows
  if (results.length > 0) {
    const batchStart = data.length - results.length;
    sheet.getRange(batchStart + 2, kpiSplitCol, results.length, 1).setValues(results);
  }

  // Finished — clean up row bookmark
  props.deleteProperty('progress_row');
  return true;
}

function inferToolForInterventions(startTime) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName('Events');

  if (!sheet) throw new Error('Events sheet not found');

  const lastRow = sheet.getLastRow();
  if (lastRow <= 1) return true;

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const columnIndices = {};
  for (let i = 0; i < headers.length; i++) {
    columnIndices[headers[i]] = i + 1;
  }

  // Use same resolution logic as setupPartialKpiColumn: header lookup with named-range fallback
  const stateCol = columnIndices['state'] || getColumnByAlias('state');
  const toolNameCol = columnIndices['tool_name'];

  if (!toolNameCol) return true; // tool_name not yet present — skip silently

  const props = PropertiesService.getScriptProperties();
  const resumeRow = parseInt(props.getProperty('progress_row') || '0', 10);
  const stateData = sheet.getRange(2, stateCol, lastRow - 1, 1).getValues();
  const toolNames = sheet.getRange(2, toolNameCol, lastRow - 1, 1).getValues();

  let modified = false;

  for (let i = resumeRow; i < stateData.length; i++) {
    if (stateData[i][0] === 'WAITING_FOR_OPERATOR' && !toolNames[i][0]) {
      // Walk upward to find the nearest preceding PICKING row
      for (let j = i - 1; j >= 0; j--) {
        if (stateData[j][0] === 'PICKING' && toolNames[j][0]) {
          toolNames[i][0] = toolNames[j][0];
          modified = true;
          break;
        }
      }
    }

    if (new Date() - startTime > TIME_LIMIT_MS) {
      // Write what we've inferred so far, then pause
      if (modified) {
        sheet.getRange(2, toolNameCol, toolNames.length, 1).setValues(toolNames);
      }
      const nextRow = i + 1;
      props.setProperty('progress_row', String(nextRow));
      spreadsheet.toast(
        `Pausing — processed ${nextRow} of ${stateData.length} rows. Re-run to continue.`,
        'Progress saved',
        10
      );
      return false;
    }
  }

  if (modified) {
    sheet.getRange(2, toolNameCol, toolNames.length, 1).setValues(toolNames);
  }

  props.deleteProperty('progress_row');
  return true;
}

function setupColumnsWithFormulas() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName('Events');

  if (!sheet) {
    throw new Error('Events sheet not found');
  }

  const binChangeFormula = `=IF(kpi_split_category="replacing-bin",IF(event_duration_s>9,9,event_duration_s),0)`;
  addColumnWithAliasAndFormula('bin_change_time', binChangeFormula);

  // Add helper column for tool change detection
  const toolChangeDurationFormula = `=SUM(operating_duration_s-operating_duration_wo_tool_change)`;
  addColumnWithAliasAndFormula('tool_change_duration', toolChangeDurationFormula);

  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const longerCol = getColumnLetter(headers.indexOf('dimension_longer_m') + 1);
  const shorterCol = getColumnLetter(headers.indexOf('dimension_shorter_m') + 1);
  const areaFormula = `=${longerCol}2*${shorterCol}2`;
  addColumnWithAliasAndFormula('area', areaFormula);

  const VERTICAL_MAX_LONGER_M = 0.27;
  const SEMI_VERTICAL_MIN_LONGER_M = 0.27;
  const toolNameCol = getColumnLetter(headers.indexOf('tool_name') + 1);
  const areaCol = getColumnLetter(getOrCreateColumnByAlias('area'));
  const isVerticalOrSurface = `OR(${toolNameCol}2="tc_hermes_v7_surface",${toolNameCol}2="tc_hermes_v7_edge_vertical")`;
  const itemTypeFormula = `=IF(${toolNameCol}2="tc_hermes_v7_edge_flat","flat",IF(AND(${isVerticalOrSurface},${longerCol}2<${VERTICAL_MAX_LONGER_M}),"vertical",IF(AND(${isVerticalOrSurface},${longerCol}2>=${SEMI_VERTICAL_MIN_LONGER_M}),"semi-vertical",IF(${toolNameCol}2="tc_triflow","fashion",IF(${toolNameCol}2="tc_flute","accessory","other")))))`;
  addColumnWithAliasAndFormula('item_type', itemTypeFormula);
}

function getColumnLetter(columnNumber) {
  let letter = '';
  while (columnNumber > 0) {
    const remainder = (columnNumber - 1) % 26;
    letter = String.fromCharCode(65 + remainder) + letter;
    columnNumber = Math.floor((columnNumber - 1) / 26);
  }
  return letter;
}

function getOrCreateColumnByAlias(alias) {
  try {
    return getColumnByAlias(alias)
  } catch {
    return addColumnWithAlias(alias);
  }
}

function getColumnByAlias(alias) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const namedRanges = spreadsheet.getNamedRanges();
  for (let namedRange of namedRanges) {
    if (namedRange.getName() === alias) {
      return namedRange.getRange().getColumn();
    }
  }

  throw new Error(`no column ${alias}`)
}

function addColumnWithAlias(alias) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName('Events');

  const newColumn = sheet.getLastColumn() + 1;
  sheet.getRange(1, newColumn).setValue(alias);

  const columnLetter = getColumnLetter(newColumn);
  const namedRange = sheet.getRange(`${columnLetter}:${columnLetter}`);
  spreadsheet.setNamedRange(alias, namedRange);

  return newColumn;
}

function addColumnWithAliasAndFormula(alias, formula) {
  const column = getOrCreateColumnByAlias(alias);
  setColumnFormula(alias, formula);
  return column;
}

function setColumnFormula(columnAlias, formula) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = spreadsheet.getSheetByName('Events');

  const column = getOrCreateColumnByAlias(columnAlias)
  const lastRow = sheet.getLastRow();


  if (lastRow > 1 && formula) {
    const formulaRange = sheet.getRange(2, column, lastRow - 1, 1);
    formulaRange.setFormula(formula);
  }

  return column;
}

function getOccurrencesFormula(kpiSplitCategory, itemType) {
  return `=COUNTUNIQUEIFS(request_uid,kpi_split_category,"${kpiSplitCategory}",item_type,"${itemType}")`;
}

function getRowCountOccurrencesFormula(kpiSplitCategory, itemType) {
  // Some categories (interventions, jogging) don't have request_uid assigned and have one row per event,
  // so we count rows with COUNTIFS instead of COUNTUNIQUEIFS(request_uid, ...).
  return `=COUNTIFS(kpi_split_category,"${kpiSplitCategory}",item_type,"${itemType}")`;
}

const EXCLUSION_CRITERIA = `IF(Summary!exclude_contractual_exclusions,Events!is_contractual_exclusion,Events!request_uid),IF(Summary!exclude_contractual_exclusions,FALSE,"<>"),Events!is_excluded,FALSE`;

// Operational cycle time formula, built from named ranges so it can be embedded inline.
// = weighted average picking time per success + common (per-event) overhead
const OCT_FORMULA = '(' + ITEM_TYPES.map(t => t.label.replace(/-/g, '_') + '_picking_time').join('+') + ')/total_successes+SUM(common_cycle_times)';

function getFirstPickSuccessesFormula(itemType) {
  return `=COUNTUNIQUEIFS(Events!request_uid,Events!request_policy,"success",Events!number_of_pick_attempts,1,Events!item_type,"${itemType}",${EXCLUSION_CRITERIA})`;
}

function getFilteredTotalSuccessesFormula(itemType) {
  return `=COUNTUNIQUEIFS(Events!request_uid,Events!request_policy,"success",Events!item_type,"${itemType}",${EXCLUSION_CRITERIA})`;
}

function getHappyPathTimeFormula(kpiSplitCategory, row, itemType) {
  const criteria = `Events!kpi_split_category,"${kpiSplitCategory}",Events!item_type,"${itemType}"`;
  return `=IFERROR(SUMIFS(Events!operating_duration_wo_tool_change,${criteria})/D${row},0)`;
}

function getRelativeTimeFormula(kpiSplitCategory, row, happyPathRef, successesRef, itemType) {
  const criteria = `Events!kpi_split_category,"${kpiSplitCategory}",Events!item_type,"${itemType}"`;
  return `=IFERROR((SUMIFS(Events!operating_duration_wo_tool_change,${criteria})/D${row}-${happyPathRef})*D${row}/${successesRef},0)`;
}

function getAbsoluteTimeFormula(kpiSplitCategory, successesRef, itemType) {
  const criteria = `Events!kpi_split_category,"${kpiSplitCategory}",Events!item_type,"${itemType}"`;
  return `=IFERROR(SUMIFS(Events!operating_duration_wo_tool_change,${criteria})/${successesRef},0)`;
}

function addNamedRangeForCell(sheet, row, column, name) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const cell = sheet.getRange(row, column);
  spreadsheet.setNamedRange(name, cell);
}

function addNamedRangeForRange(sheet, startRow, startCol, endRow, endCol, name) {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
  const range = sheet.getRange(startRow, startCol, endRow - startRow + 1, endCol - startCol + 1);
  spreadsheet.setNamedRange(name, range);
}

function createPartialKPIsSheet() {
  const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();

  let partialKPIsSheet = spreadsheet.getSheetByName('partial KPIs');
  if (partialKPIsSheet) {
    spreadsheet.deleteSheet(partialKPIsSheet);
  }
  partialKPIsSheet = spreadsheet.insertSheet('partial KPIs');

  // Add VERSION header in the first row
  partialKPIsSheet.getRange(1, 1, 1, 7).merge();
  partialKPIsSheet.getRange(1, 1).setValue(VERSION);
  partialKPIsSheet.getRange(1, 1).setFontSize(18);
  partialKPIsSheet.getRange(1, 1).setFontWeight('bold');
  partialKPIsSheet.getRange(1, 1).setHorizontalAlignment('center');

  // Column headers in row 2
  partialKPIsSheet.getRange(2, 1).setValue('name');
  partialKPIsSheet.getRange(2, 2).setValue('cycle time');
  partialKPIsSheet.getRange(2, 3).setValue('operational cycle\ntime contribution');
  partialKPIsSheet.getRange(2, 4).setValue('occurences');
  partialKPIsSheet.getRange(2, 5).setValue('% of succesfull\nrequests');
  partialKPIsSheet.getRange(2, 6).setValue('UPH gain\n(if eliminated)');
  partialKPIsSheet.getRange(2, 7).setValue('UPH contribution\n(sums to total UPH)');

  const KPIs = [
    'happy path',
    'non 1st pick',
    'hilda when success',
    'extra scanning actions',
    'complex successes',
    'rejection-scan-no-barcodes',
    'rejection putting back to source',
    'rejections other',
    'fatal',
    'interventions',
    'jogging'
  ];

  const categories = ITEM_TYPES.map(({ label }) => ({
    label,
    itemType: label,
    successesVar: label.replace(/-/g, '_') + '_successes',
  }));

  let currentRow = 3;
  const categoryStartRows = [];

  // Set up KPI rows for each category
  for (const category of categories) {
    categoryStartRows.push(currentRow);
    category.happyPathRow = currentRow;
    const startRow = currentRow;
    for (const kpi of KPIs) {
      setupKPIFormulas(partialKPIsSheet, currentRow, kpi, category);
      currentRow++;
    }
    // Add named range for this category's cycle times (column B)
    const rangeName = category.label.replace('-', '_') + '_cycle_times';
    addNamedRangeForRange(partialKPIsSheet, startRow, 2, currentRow - 1, 2, rangeName);
  }

  // Common KPIs (not split by category)
  const commonKPIStartRow = currentRow;
  currentRow = setupCommonKPIFormulas(partialKPIsSheet, currentRow);

  // Sum of column C
  const commonKPIEndRow = currentRow - 1;
  const sumRow = currentRow;
  partialKPIsSheet.getRange(sumRow, 1).setValue('TOTAL');
  partialKPIsSheet.getRange(sumRow, 3).setFormula(`=SUM(C3:C${sumRow-1})`);
  currentRow++;

  // Unavailable row (count + total time as hh:mm:ss)
  const unavailableRow = currentRow;
  partialKPIsSheet.getRange(unavailableRow, 1).setValue('unavailable');
  partialKPIsSheet.getRange(unavailableRow, 2).setFormula(
    `=SUMIFS(Events!event_duration_s,Events!kpi_split_category,"unavailable")/86400`
  );
  partialKPIsSheet.getRange(unavailableRow, 4).setFormula(
    `=COUNTIF(Events!kpi_split_category,"unavailable")`
  );
  currentRow++;

  // Excluded row (count + total time as hh:mm:ss)
  const excludedRow = currentRow;
  partialKPIsSheet.getRange(excludedRow, 1).setValue('excluded');
  partialKPIsSheet.getRange(excludedRow, 2).setFormula(
    `=SUMIFS(Events!event_duration_s,Events!kpi_split_category,"excluded")/86400`
  );
  partialKPIsSheet.getRange(excludedRow, 4).setFormula(
    `=COUNTIF(Events!kpi_split_category,"excluded")`
  );
  currentRow++;

  // Named ranges for common KPIs
  addNamedRangeForRange(partialKPIsSheet, commonKPIStartRow, 2, commonKPIStartRow + 7, 2, 'common_cycle_times');
  addNamedRangeForCell(partialKPIsSheet, commonKPIStartRow, 2, 'bin_exchange_time');
  addNamedRangeForCell(partialKPIsSheet, commonKPIStartRow + 1, 2, 'tool_change_time');
  addNamedRangeForCell(partialKPIsSheet, commonKPIStartRow + 2, 2, 'picking_interrupted_time');
  addNamedRangeForCell(partialKPIsSheet, commonKPIStartRow + 7, 2, 'other_cycle_time');
  addNamedRangeForCell(partialKPIsSheet, commonKPIStartRow + 1, 4, 'tool_change_occurrences');

  // 1st pick success rate section
  const firstPickStartRow = currentRow;
  currentRow = setup1stPickSuccessRateSection(partialKPIsSheet, currentRow, categories);

  // Item type distribution tile (columns I-J, anchored at top of sheet)
  setupItemTypeDistributionTile(partialKPIsSheet, categories);

  // Rejections summary tile (columns I-K, below item type distribution)
  // Item type tile uses rows 2-10 (header + col headers + 7 categories), so start at row 12.
  setupRejectionsSummaryTile(partialKPIsSheet, 12);

  // Sanity check section
  const sanityPassedRow = currentRow;
  currentRow = setupSanityCheckSection(partialKPIsSheet, currentRow);
  const sanityHeaderRow = sanityPassedRow + 2;
  const sanityEndRow = currentRow - 1;

  // Parameters section (success counts used by formulas above)
  const paramsPassedRow = currentRow;
  currentRow = setupParametersSection(partialKPIsSheet, currentRow);
  const paramsHeaderRow = paramsPassedRow + 1;
  const paramsEndRow = currentRow - 1;

  // ── Formatting ──

  // Number formats
  partialKPIsSheet.getRange(3, 2, currentRow - 2, 1).setNumberFormat('0.00');
  partialKPIsSheet.getRange(3, 3, currentRow - 2, 1).setNumberFormat('0.00');
  partialKPIsSheet.getRange(3, 5, currentRow - 2, 1).setNumberFormat('0.00%');
  partialKPIsSheet.getRange(3, 6, currentRow - 2, 1).setNumberFormat('0.0');
  partialKPIsSheet.getRange(3, 7, currentRow - 2, 1).setNumberFormat('0.0');

  // Re-apply duration format for unavailable/excluded (bulk '0.00' above overwrites it)
  partialKPIsSheet.getRange(unavailableRow, 2).setNumberFormat('[h]:mm:ss');
  partialKPIsSheet.getRange(excludedRow, 2).setNumberFormat('[h]:mm:ss');

  // Column widths
  partialKPIsSheet.setColumnWidth(1, 300);
  partialKPIsSheet.setColumnWidth(2, 120);
  partialKPIsSheet.setColumnWidth(3, 160);
  partialKPIsSheet.setColumnWidth(4, 110);
  partialKPIsSheet.setColumnWidth(5, 130);
  partialKPIsSheet.setColumnWidth(6, 130);
  partialKPIsSheet.setColumnWidth(7, 130);

  // Freeze header rows so they stay visible when scrolling
  partialKPIsSheet.setFrozenRows(2);

  // Header row (row 2) styling
  const headerRange = partialKPIsSheet.getRange(2, 1, 1, 7);
  headerRange.setFontWeight('bold');
  headerRange.setBackground('#4a86c8');
  headerRange.setFontColor('#ffffff');
  headerRange.setWrapStrategy(SpreadsheetApp.WrapStrategy.WRAP);
  headerRange.setVerticalAlignment('middle');
  headerRange.setHorizontalAlignment('center');
  headerRange.setBorder(null, null, true, null, null, null, '#2b5d9e', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  // Right-align numeric columns (B-G) for all data rows
  partialKPIsSheet.getRange(3, 2, currentRow - 2, 6).setHorizontalAlignment('right');

  // Alternating category group backgrounds
  const groupColors = ['#e8f0fe', '#f3e8fd'];
  for (let c = 0; c < categories.length; c++) {
    const groupStart = categoryStartRows[c];
    const groupEnd = (c < categories.length - 1) ? categoryStartRows[c + 1] - 1 : commonKPIStartRow - 1;
    const numRows = groupEnd - groupStart + 1;
    partialKPIsSheet.getRange(groupStart, 1, numRows, 7).setBackground(groupColors[c % 2]);
  }

  // Category group top borders
  for (const startRow of categoryStartRows) {
    partialKPIsSheet.getRange(startRow, 1, 1, 7)
      .setBorder(true, null, null, null, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
  }

  // Common KPIs section - light orange background
  partialKPIsSheet.getRange(commonKPIStartRow, 1, commonKPIEndRow - commonKPIStartRow + 1, 7)
    .setBackground('#fce8b2');
  partialKPIsSheet.getRange(commonKPIStartRow, 1, 1, 7)
    .setBorder(true, null, null, null, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  // Sum/TOTAL row styling - light green with top and bottom borders
  partialKPIsSheet.getRange(sumRow, 1, 1, 7).setFontWeight('bold');
  partialKPIsSheet.getRange(sumRow, 1, 1, 7).setBackground('#d9ead3');
  partialKPIsSheet.getRange(sumRow, 1, 1, 7)
    .setBorder(true, null, true, null, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  // Sanity checks section - light gray background
  partialKPIsSheet.getRange(sanityHeaderRow, 1, sanityEndRow - sanityHeaderRow + 1, 5)
    .setBackground('#f3f3f3');
  partialKPIsSheet.getRange(sanityHeaderRow, 1, 1, 5)
    .setBorder(true, null, null, null, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);

  // Parameters section - light gray background
  partialKPIsSheet.getRange(paramsHeaderRow, 1, paramsEndRow - paramsHeaderRow + 1, 5)
    .setBackground('#f3f3f3');
  partialKPIsSheet.getRange(paramsHeaderRow, 1, 1, 5)
    .setBorder(true, null, null, null, null, null, '#000000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
}

function setupKPIFormulas(sheet, row, kpiName, category) {
  const { label, itemType, successesVar, happyPathRow } = category;
  const happyPathRef = `$B$${happyPathRow}`;

  let kpiSplitCategory = '';
  let timePerPickFormula = '';
  let percentSuccessFormula = '';

  sheet.getRange(row, 1).setValue(`${label} ${kpiName}`);

  if (kpiName === 'happy path') {
    kpiSplitCategory = 'happy-path';
    timePerPickFormula = getHappyPathTimeFormula(kpiSplitCategory, row, itemType);
    percentSuccessFormula = `=IFERROR(D${row}/total_successes,0)`;
  } else if (kpiName === 'non 1st pick') {
    kpiSplitCategory = 'extra-pick-attempts';
    timePerPickFormula = getRelativeTimeFormula(kpiSplitCategory, row, happyPathRef, successesVar, itemType);
    percentSuccessFormula = `=IFERROR(D${row}/total_successes,0)`;
  } else if (kpiName === 'hilda when success') {
    kpiSplitCategory = 'with-hilda';
    timePerPickFormula = getRelativeTimeFormula(kpiSplitCategory, row, happyPathRef, successesVar, itemType);
    percentSuccessFormula = `=IFERROR(D${row}/total_successes,0)`;
  } else if (kpiName === 'extra scanning actions') {
    kpiSplitCategory = 'extra-scanning-actions';
    timePerPickFormula = getRelativeTimeFormula(kpiSplitCategory, row, happyPathRef, successesVar, itemType);
    percentSuccessFormula = `=IFERROR(D${row}/total_successes,0)`;
  } else if (kpiName === 'complex successes') {
    kpiSplitCategory = 'other-success';
    timePerPickFormula = getRelativeTimeFormula(kpiSplitCategory, row, happyPathRef, successesVar, itemType);
    percentSuccessFormula = `=IFERROR(D${row}/total_successes,0)`;
  } else if (kpiName === 'rejection-scan-no-barcodes') {
    kpiSplitCategory = 'rejection-scan-no-barcodes';
    timePerPickFormula = getAbsoluteTimeFormula(kpiSplitCategory, successesVar, itemType);
    percentSuccessFormula = '0';
  } else if (kpiName === 'rejection putting back to source') {
    kpiSplitCategory = 'rejection-item-too-long';
    timePerPickFormula = getAbsoluteTimeFormula(kpiSplitCategory, successesVar, itemType);
    percentSuccessFormula = '0';
  } else if (kpiName === 'rejections other') {
    kpiSplitCategory = 'rejection';
    timePerPickFormula = getAbsoluteTimeFormula(kpiSplitCategory, successesVar, itemType);
    percentSuccessFormula = '0';
  } else if (kpiName === 'fatal') {
    kpiSplitCategory = 'fatal';
    timePerPickFormula = getAbsoluteTimeFormula(kpiSplitCategory, successesVar, itemType);
    percentSuccessFormula = '0';
  } else if (kpiName === 'interventions') {
    kpiSplitCategory = 'intervention';
    timePerPickFormula = getAbsoluteTimeFormula(kpiSplitCategory, successesVar, itemType);
    percentSuccessFormula = '0';
  } else if (kpiName === 'jogging') {
    kpiSplitCategory = 'jogging';
    timePerPickFormula = getAbsoluteTimeFormula(kpiSplitCategory, successesVar, itemType);
    percentSuccessFormula = '0';
  } else {
    throw new Error(`kpi not handled ${kpiName}`);
  }

  sheet.getRange(row, 2).setFormula(timePerPickFormula);
  sheet.getRange(row, 3).setFormula(`=B${row}*${successesVar}/total_successes`);
  const occurrencesFormula = (kpiSplitCategory === 'intervention' || kpiSplitCategory === 'jogging')
    ? getRowCountOccurrencesFormula(kpiSplitCategory, itemType)
    : getOccurrencesFormula(kpiSplitCategory, itemType);
  sheet.getRange(row, 4).setFormula(occurrencesFormula);
  sheet.getRange(row, 5).setFormula(percentSuccessFormula);
  // Col F — marginal UPH gain: how much UPH improves if this row's contribution disappears.
  // Col G — additive UPH contribution: this row's share of total UPH (values sum to current UPH).
  const actualContribution = `B${row}*${successesVar}/total_successes`;
  sheet.getRange(row, 6).setFormula(
    `=IFERROR(LET(oct,${OCT_FORMULA},contribution,${actualContribution},3600/(oct-contribution)-3600/oct),"")`
  );
  sheet.getRange(row, 7).setFormula(
    `=IFERROR(LET(oct,${OCT_FORMULA},contribution,${actualContribution},contribution*3600/oct^2),"")`
  );
}

function setup1stPickSuccessRateSection(sheet, startRow, categories) {
  let currentRow = startRow + 1; // blank separator row

  // Section header
  sheet.getRange(currentRow, 1).setValue('1ST PICK SUCCESS RATE');
  sheet.getRange(currentRow, 1).setFontWeight('bold');
  currentRow++;

  // Column headers
  sheet.getRange(currentRow, 1).setValue('category');
  sheet.getRange(currentRow, 2).setValue('1st pick successes');
  sheet.getRange(currentRow, 3).setValue('total successes');
  sheet.getRange(currentRow, 4).setValue('rate');
  sheet.getRange(currentRow, 1, 1, 4).setFontWeight('bold');
  currentRow++;

  // One row per category
  for (const { label, itemType } of categories) {
    sheet.getRange(currentRow, 1).setValue(label);
    sheet.getRange(currentRow, 2).setFormula(getFirstPickSuccessesFormula(itemType));
    sheet.getRange(currentRow, 3).setFormula(getFilteredTotalSuccessesFormula(itemType));
    sheet.getRange(currentRow, 4).setFormula(`=IFERROR(B${currentRow}/C${currentRow},0)`);
    currentRow++;
  }

  // Format rate column as percentage
  sheet.getRange(startRow + 3, 4, categories.length, 1).setNumberFormat('0.00%');

  return currentRow;
}

function setupItemTypeDistributionTile(sheet, categories) {
  const COL = 9; // column I — right of the main A-G content area (H left as buffer)
  let row = 2;

  // Tile header
  sheet.getRange(row, COL, 1, 2).merge()
    .setValue('ITEM TYPE DISTRIBUTION')
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setBackground('#4a86c8')
    .setFontColor('#ffffff');
  row++;

  // Column headers
  sheet.getRange(row, COL).setValue('category').setFontWeight('bold');
  sheet.getRange(row, COL + 1).setValue('% of all items').setFontWeight('bold');
  row++;

  // One row per category
  const dataStartRow = row;
  for (const { label, itemType } of categories) {
    sheet.getRange(row, COL).setValue(label);
    sheet.getRange(row, COL + 1).setFormula(
      `=IFERROR(COUNTIF(Events!item_type,"${itemType}")/COUNTA(Events!item_type),0)`
    );
    row++;
  }

  // Format % column
  sheet.getRange(dataStartRow, COL + 1, categories.length, 1).setNumberFormat('0.00%');

  // Column widths for the tile
  sheet.setColumnWidth(COL, 130);
  sheet.setColumnWidth(COL + 1, 120);
}

function setupRejectionsSummaryTile(sheet, startRow) {
  const COL = 9; // column I — same as item type distribution tile
  let row = startRow;

  const rejectionTypes = [
    { label: 'scan no barcodes',          category: 'rejection-scan-no-barcodes', useRowCount: false },
    { label: 'item too long',             category: 'rejection-item-too-long',    useRowCount: false },
    { label: 'other rejections',          category: 'rejection',                  useRowCount: false },
    { label: 'manual rejection (upfront)', category: 'upfront_manual_rejection',  useRowCount: true  },
  ];

  // Tile header
  sheet.getRange(row, COL, 1, 3).merge()
    .setValue('REJECTIONS SUMMARY')
    .setFontWeight('bold')
    .setHorizontalAlignment('center')
    .setBackground('#4a86c8')
    .setFontColor('#ffffff');
  row++;

  // Column headers
  sheet.getRange(row, COL).setValue('type').setFontWeight('bold');
  sheet.getRange(row, COL + 1).setValue('count').setFontWeight('bold');
  sheet.getRange(row, COL + 2).setValue('% of total events').setFontWeight('bold');
  row++;

  // One row per rejection type
  const dataStartRow = row;
  for (const { label, category, useRowCount } of rejectionTypes) {
    sheet.getRange(row, COL).setValue(label);
    const countFormula = useRowCount
      ? `=COUNTIF(kpi_split_category,"${category}")`
      : `=COUNTUNIQUEIFS(request_uid,kpi_split_category,"${category}")`;
    sheet.getRange(row, COL + 1).setFormula(countFormula);
    sheet.getRange(row, COL + 2).setFormula(`=IFERROR(J${row}/total_events,0)`);
    row++;
  }

  // Total row
  sheet.getRange(row, COL).setValue('TOTAL').setFontWeight('bold');
  sheet.getRange(row, COL + 1).setFormula(`=SUM(J${dataStartRow}:J${row - 1})`);
  sheet.getRange(row, COL + 2).setFormula(`=IFERROR(J${row}/total_events,0)`);

  // Format % column (data rows + total)
  sheet.getRange(dataStartRow, COL + 2, row - dataStartRow + 1, 1).setNumberFormat('0.00%');

  // Column widths
  sheet.setColumnWidth(COL, 200);
  sheet.setColumnWidth(COL + 1, 80);
  sheet.setColumnWidth(COL + 2, 140);
}

function setupCommonKPIFormulas(sheet, startRow) {
  let currentRow = startRow;

  // Common KPI rows contribute B_row directly to OCT (via SUM(common_cycle_times)),
  // so eliminating one reduces OCT by exactly B_row.
  const commonUphGain = (row) =>
    `=IFERROR(LET(oct,${OCT_FORMULA},3600/(oct-B${row})-3600/oct),"")`;
  const commonUphContrib = (row) =>
    `=IFERROR(LET(oct,${OCT_FORMULA},B${row}*3600/oct^2),"")`;

  // Bin exchange KPI
  sheet.getRange(currentRow, 1).setValue('bin exchange');
  const binExchangeFormula = `=SUM(bin_change_time) / total_successes`;
  sheet.getRange(currentRow, 2).setFormula(binExchangeFormula);
  sheet.getRange(currentRow, 3).setFormula(binExchangeFormula); // Same value for normalized
  const binExchangeOccurrences = `=COUNTIFS(kpi_split_category,"replacing-bin", bin_change_time, ">2")`;
  sheet.getRange(currentRow, 4).setFormula(binExchangeOccurrences);
  sheet.getRange(currentRow, 6).setFormula(commonUphGain(currentRow));
  sheet.getRange(currentRow, 7).setFormula(commonUphContrib(currentRow));
  currentRow++;

  // Tool change KPI
  sheet.getRange(currentRow, 1).setValue('tool change');
  const toolChangeFormula = `=SUM(Events!tool_change_duration)/total_successes`;
  sheet.getRange(currentRow, 2).setFormula(toolChangeFormula);
  sheet.getRange(currentRow, 3).setFormula(toolChangeFormula); // Same value for normalized
  const toolChangeOccurrences = `=COUNTIF(Events!tool_change_duration,">2")`;
  sheet.getRange(currentRow, 4).setFormula(toolChangeOccurrences);
  sheet.getRange(currentRow, 6).setFormula(commonUphGain(currentRow));
  sheet.getRange(currentRow, 7).setFormula(commonUphContrib(currentRow));
  currentRow++;

  // Picking interrupted KPI
  sheet.getRange(currentRow, 1).setValue('picking interrupted');
  const pickingInterruptedFormula = `=IFERROR(SUMIFS(Events!operating_duration_wo_tool_change,Events!kpi_split_category,"picking-interrupted")/total_successes,0)`;
  sheet.getRange(currentRow, 2).setFormula(pickingInterruptedFormula);
  sheet.getRange(currentRow, 3).setFormula(pickingInterruptedFormula); // Same value for normalized
  const pickingInterruptedOccurrences = `=COUNTIF(Events!kpi_split_category,"picking-interrupted")`;
  sheet.getRange(currentRow, 4).setFormula(pickingInterruptedOccurrences);
  sheet.getRange(currentRow, 6).setFormula(commonUphGain(currentRow));
  sheet.getRange(currentRow, 7).setFormula(commonUphContrib(currentRow));
  currentRow++;

  // Empty bin HILDAs — request_policy='empty source', no item_type, amortised over all successes
  sheet.getRange(currentRow, 1).setValue('Empty bin HILDAs');
  const binReleaseFormula = `=IFERROR(SUMIFS(Events!operating_duration_wo_tool_change,Events!kpi_split_category,"bin_release_HILDA")/total_successes,0)`;
  sheet.getRange(currentRow, 2).setFormula(binReleaseFormula);
  sheet.getRange(currentRow, 3).setFormula(binReleaseFormula); // Same value for normalized
  const binReleaseOccurrences = `=COUNTIF(Events!kpi_split_category,"bin_release_HILDA")`;
  sheet.getRange(currentRow, 4).setFormula(binReleaseOccurrences);
  sheet.getRange(currentRow, 6).setFormula(commonUphGain(currentRow));
  sheet.getRange(currentRow, 7).setFormula(commonUphContrib(currentRow));
  currentRow++;

  // Bin release failed HILDAs
  sheet.getRange(currentRow, 1).setValue('bin release failed HILDA');
  const binReleaseFailedFormula = `=IFERROR(SUMIFS(Events!operating_duration_wo_tool_change,Events!kpi_split_category,"bin_release_failed_hilda")/total_successes,0)`;
  sheet.getRange(currentRow, 2).setFormula(binReleaseFailedFormula);
  sheet.getRange(currentRow, 3).setFormula(binReleaseFailedFormula);
  sheet.getRange(currentRow, 4).setFormula(`=COUNTIF(Events!kpi_split_category,"bin_release_failed_hilda")`);
  sheet.getRange(currentRow, 6).setFormula(commonUphGain(currentRow));
  sheet.getRange(currentRow, 7).setFormula(commonUphContrib(currentRow));
  currentRow++;

  // Pocket sorter errors
  sheet.getRange(currentRow, 1).setValue('pocket sorter error');
  const pocketSorterFormula = `=IFERROR(SUMIFS(Events!operating_duration_wo_tool_change,Events!kpi_split_category,"pocket_sorter_error")/total_successes,0)`;
  sheet.getRange(currentRow, 2).setFormula(pocketSorterFormula);
  sheet.getRange(currentRow, 3).setFormula(pocketSorterFormula);
  sheet.getRange(currentRow, 4).setFormula(`=COUNTIF(Events!kpi_split_category,"pocket_sorter_error")`);
  sheet.getRange(currentRow, 6).setFormula(commonUphGain(currentRow));
  sheet.getRange(currentRow, 7).setFormula(commonUphContrib(currentRow));
  currentRow++;

  // Upfront manual rejection of the bin
  sheet.getRange(currentRow, 1).setValue('Upfront manual rejection of the bin');
  const manualRejectionFormula = `=IFERROR(SUMIFS(Events!operating_duration_wo_tool_change,Events!kpi_split_category,"upfront_manual_rejection")/total_successes,0)`;
  sheet.getRange(currentRow, 2).setFormula(manualRejectionFormula);
  sheet.getRange(currentRow, 3).setFormula(manualRejectionFormula);
  sheet.getRange(currentRow, 4).setFormula(`=COUNTIF(Events!kpi_split_category,"upfront_manual_rejection")`);
  sheet.getRange(currentRow, 6).setFormula(commonUphGain(currentRow));
  sheet.getRange(currentRow, 7).setFormula(commonUphContrib(currentRow));
  currentRow++;

  // Other KPI
  sheet.getRange(currentRow, 1).setValue('other');
  const otherFormula = `=IFERROR(SUMIFS(Events!operating_duration_wo_tool_change,Events!kpi_split_category,"other")/total_successes,0)`;
  sheet.getRange(currentRow, 2).setFormula(otherFormula);
  sheet.getRange(currentRow, 3).setFormula(otherFormula); // Same value for normalized
  const otherOccurrences = `=COUNTIF(Events!kpi_split_category,"other")`;
  sheet.getRange(currentRow, 4).setFormula(otherOccurrences);
  sheet.getRange(currentRow, 6).setFormula(commonUphGain(currentRow));
  sheet.getRange(currentRow, 7).setFormula(commonUphContrib(currentRow));
  currentRow++;

  return currentRow;
}

function setupSanityCheckSection(sheet, startRow) {
  // Leave 2 blank rows
  let currentRow = startRow + 2;

  // Section header
  sheet.getRange(currentRow, 1).setValue('SANITY CHECKS');
  sheet.getRange(currentRow, 1).setFontWeight('bold');
  currentRow++;

  // Column sub-headers: label | partial KPIs | reference | delta | status
  sheet.getRange(currentRow, 2).setValue('partial KPIs');
  sheet.getRange(currentRow, 3).setValue('reference');
  sheet.getRange(currentRow, 4).setValue('delta');
  sheet.getRange(currentRow, 5).setValue('status');
  sheet.getRange(currentRow, 1, 1, 5).setFontWeight('bold').setFontStyle('italic');
  currentRow++;

  // ── COVERAGE ────────────────────────────────────────────────────────────
  sheet.getRange(currentRow, 1).setValue('— coverage —').setFontColor('#666666');
  currentRow++;

  // Total events
  const totalEventsRow = currentRow;
  sheet.getRange(currentRow, 1).setValue('total events');
  sheet.getRange(currentRow, 2).setFormula('=COUNTA(Events!request_uid)');
  addNamedRangeForCell(sheet, currentRow, 2, 'total_events');
  currentRow++;

  // Unclassified events (blank kpi_split_category)
  sheet.getRange(currentRow, 1).setValue('unclassified events');
  sheet.getRange(currentRow, 2).setFormula('=COUNTBLANK(Events!kpi_split_category)');
  sheet.getRange(currentRow, 3).setValue(0);
  sheet.getRange(currentRow, 4).setFormula(`=B${currentRow}-C${currentRow}`);
  sheet.getRange(currentRow, 5).setFormula(`=IF(D${currentRow}=0,"✓","⚠ CHECK")`);
  currentRow++;

  // ── SUCCESSES ───────────────────────────────────────────────────────────
  sheet.getRange(currentRow, 1).setValue('— successes —').setFontColor('#666666');
  currentRow++;

  // total_successes vs Summary
  sheet.getRange(currentRow, 1).setValue('total successes');
  sheet.getRange(currentRow, 2).setFormula('=total_successes');
  sheet.getRange(currentRow, 3).setFormula('=IFERROR(Summary!D20+Summary!H20,"—")');
  sheet.getRange(currentRow, 4).setFormula(`=IFERROR(B${currentRow}-C${currentRow},"—")`);
  sheet.getRange(currentRow, 5).setFormula(`=IFERROR(IF(D${currentRow}=0,"✓","⚠ CHECK"),"—")`);
  currentRow++;

  // Success rate (partial KPIs vs Summary)
  sheet.getRange(currentRow, 1).setValue('success rate');
  sheet.getRange(currentRow, 2).setFormula(`=IFERROR(total_successes/B${totalEventsRow},0)`);
  sheet.getRange(currentRow, 3).setFormula('=IFERROR(Summary!success_rate,"—")');
  sheet.getRange(currentRow, 4).setFormula(`=IFERROR(B${currentRow}-C${currentRow},"—")`);
  sheet.getRange(currentRow, 5).setFormula(`=IFERROR(IF(ABS(D${currentRow})<0.001,"✓","⚠ CHECK"),"—")`);
  sheet.getRange(currentRow, 2).setNumberFormat('0.00%');
  sheet.getRange(currentRow, 3).setNumberFormat('0.00%');
  currentRow++;

  // ── CYCLE TIME ──────────────────────────────────────────────────────────
  sheet.getRange(currentRow, 1).setValue('— cycle time —').setFontColor('#666666');
  currentRow++;

  // Per-category picking times (total time = cycle time × successes for each category)
  const categoryPickingTimes = ITEM_TYPES.map(({ label }) => {
    const key = label.replace(/-/g, '_');
    return {
      label,
      rangeName: key + '_cycle_times',
      successesVar: key + '_successes',
      namedCell: key + '_picking_time',
    };
  });

  const pickingTimeNames = [];
  for (const cat of categoryPickingTimes) {
    sheet.getRange(currentRow, 1).setValue(`${cat.label} picking time`);
    const formula = `=SUM(${cat.rangeName})*${cat.successesVar}`;
    sheet.getRange(currentRow, 2).setFormula(formula);
    addNamedRangeForCell(sheet, currentRow, 2, cat.namedCell);
    pickingTimeNames.push(cat.namedCell);
    currentRow++;
  }

  const pickingTimeSum = pickingTimeNames.join('+');

  // Operational cycle time vs Summary
  const octRow = currentRow;
  sheet.getRange(currentRow, 1).setValue('operational cycle time');
  const avgPickingFormula = `=(${pickingTimeSum})/total_successes + SUM(common_cycle_times)`;
  sheet.getRange(currentRow, 2).setFormula(avgPickingFormula);
  sheet.getRange(currentRow, 3).setFormula('=IFERROR(Summary!operational_cycle_time,"—")');
  sheet.getRange(currentRow, 4).setFormula(`=IFERROR(B${currentRow}-C${currentRow},"—")`);
  sheet.getRange(currentRow, 5).setFormula(`=IFERROR(IF(ABS(D${currentRow})<0.5,"✓","⚠ CHECK"),"—")`);
  currentRow++;

  // Total operational time (named range preserved for use elsewhere)
  sheet.getRange(currentRow, 1).setValue('total operational time');
  const totalOpTimeFormula = `=(${pickingTimeSum} + SUM(common_cycle_times)*total_successes)`;
  sheet.getRange(currentRow, 2).setFormula(totalOpTimeFormula);
  addNamedRangeForCell(sheet, currentRow, 2, 'total_operational_time');
  currentRow++;

  // ── TOOL CHANGE ─────────────────────────────────────────────────────────
  sheet.getRange(currentRow, 1).setValue('— tool change —').setFontColor('#666666');
  currentRow++;

  sheet.getRange(currentRow, 1).setValue('total tool change time');
  sheet.getRange(currentRow, 2).setFormula('=tool_change_time*total_successes');
  addNamedRangeForCell(sheet, currentRow, 2, 'total_tool_change_time');
  currentRow++;

  sheet.getRange(currentRow, 1).setValue('average tool change time');
  sheet.getRange(currentRow, 2).setFormula('=total_tool_change_time/tool_change_occurrences');
  currentRow++;

  return currentRow;
}

function setupParametersSection(sheet, startRow) {
  let currentRow = startRow + 1;

  sheet.getRange(currentRow, 1).setValue('PARAMETERS');
  sheet.getRange(currentRow, 1).setFontWeight('bold');
  currentRow++;

  for (const { label } of ITEM_TYPES) {
    const key = label.replace(/-/g, '_');
    sheet.getRange(currentRow, 1).setValue(key + '_successes');
    sheet.getRange(currentRow, 2).setFormula(
      `=COUNTUNIQUEIFS(Events!request_uid,Events!request_policy,"success",Events!item_type,"${label}")`
    );
    addNamedRangeForCell(sheet, currentRow, 2, key + '_successes');
    currentRow++;
  }

  // total_successes
  sheet.getRange(currentRow, 1).setValue('total_successes');
  sheet.getRange(currentRow, 2).setFormula('=' + ITEM_TYPES.map(t => t.label.replace(/-/g, '_') + '_successes').join('+'));
  addNamedRangeForCell(sheet, currentRow, 2, 'total_successes');
  currentRow++;

  return currentRow;
}
