/**
 * Setup.gs
 * Handles the initialisation of subject sheets and the freeze/thaw state of the import data.
 */

const Setup = {
  
  /**
   * Prompts the user to confirm the creation of subject sheets and checks the freeze state.
   */
  triggerCreateSubjectSheets: function() {
    const ui = SpreadsheetApp.getUi();
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // 1. Initial Confirmation
    const result = ui.alert(
      'Confirm Setup',
      'Are you sure you want to create the subject sheets?',
      ui.ButtonSet.YES_NO
    );

    if (result !== ui.Button.YES) {
      ui.alert('Request cancelled.');
      return;
    }

    // 2. Import Sheet State Check
    const importSheet = ss.getSheetByName(CONFIG.IMPORT.targetSheetName);
    if (importSheet) {
      const currentStatus = importSheet.getRange(CONFIG.IMPORT.statusCell).getValue();
      
      // If it is not frozen, prompt the user
      if (currentStatus !== '🥶') {
        const freezeResult = ui.alert(
          'Freeze Import Data?',
          'The import sheet is currently active (thawed). It is recommended to freeze it before setup.\n\nWould you like to freeze the import data now?',
          ui.ButtonSet.YES_NO_CANCEL
        );

        if (freezeResult === ui.Button.YES) {
          // User chose to freeze; call our existing freeze logic
          this.freezeImportSheet();
        } else if (freezeResult === ui.Button.CANCEL || freezeResult === ui.Button.CLOSE) {
          // User bailed out entirely
          ui.alert('Setup cancelled.');
          return;
        }
        // If the user clicked NO, we simply bypass the freeze and continue.
      }
    }

    // 3. Execute Generation
    ss.toast('Starting sheet generation...', 'Typeless');
    this._generateSubjectSheets();
  },

  /**
   * PHASE A: Freeze the sheet and calculate column ownership based on next formula
   */
  freezeImportSheet: function() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(CONFIG.IMPORT.targetSheetName);
    
    if (!sheet) {
      console.log(`Sheet "${CONFIG.IMPORT.targetSheetName}" not found.`);
      ss.toast(`Error: Sheet "${CONFIG.IMPORT.targetSheetName}" not found.`, 'Typeless');
      return;
    }

    const lastCol = sheet.getLastColumn();
    const lastRow = sheet.getLastRow();
    
    let foundFormulas = [];

    if (lastCol > 0 && lastRow >= CONFIG.IMPORT.anchorRowStart) {
      const anchorRange = sheet.getRange(CONFIG.IMPORT.anchorRowStart, 1, CONFIG.IMPORT.anchorRowCount, lastCol);
      const anchorFormulas = anchorRange.getFormulas();
      
      for (let colIndex = 0; colIndex < lastCol; colIndex++) {
        let formula = "";
        let rowOffset = -1;

        if (anchorFormulas[0][colIndex] !== "") {
          formula = anchorFormulas[0][colIndex];
          rowOffset = 0;
        } else if (anchorFormulas[1][colIndex] !== "") {
          formula = anchorFormulas[1][colIndex];
          rowOffset = 1;
        }

        if (formula !== "") {
          foundFormulas.push({
            formula: formula,
            colIndex: colIndex,
            rowOffset: rowOffset
          });
        }
      }
    }

    // Scan the access sheet dynamically from row 2 to getLastRow() across B:D
    const accessSheet = ss.getSheetByName(CONFIG.IMPORT.accessSheetName);
    let foundAccessFormulas = [];

    if (accessSheet) {
      const accessLastRow = accessSheet.getLastRow();
      if (accessLastRow >= 2) {
        const accessRange = accessSheet.getRange(2, 2, accessLastRow - 1, 3);
        const accessValues = accessRange.getValues();
        const accessFormulas = accessRange.getFormulas();

        for (let r = 0; r < accessValues.length; r++) {
          const colBValue = String(accessValues[r][0]).trim().toLowerCase();
          const colDFormula = accessFormulas[r][2];

          if (colBValue.startsWith('config') && colDFormula !== '') {
            foundAccessFormulas.push({
              row: r + 2,
              formula: colDFormula,
              value: accessValues[r][2]
            });
          }
        }
      }
    }

    if (foundFormulas.length === 0 && foundAccessFormulas.length === 0) {
      console.log("No formulas found to freeze.");
      ss.toast("No formulas found to freeze.", "Typeless");
      return;
    }

    let backupData = [["Cell", "Formula", "Start Row", "Start Col", "End Col", "Sheet"]];

    for (let i = 0; i < foundFormulas.length; i++) {
      const current = foundFormulas[i];
      const startRow = CONFIG.IMPORT.anchorRowStart + current.rowOffset; // Calculate exact row (6 or 7)
      const startCol = current.colIndex + 1;
      let endCol;

      if (i < foundFormulas.length - 1) {
        endCol = foundFormulas[i + 1].colIndex; 
      } else {
        endCol = lastCol;
      }

      const cellAddress = sheet.getRange(startRow, startCol).getA1Notation();
      backupData.push([cellAddress, "'" + current.formula, startRow, startCol, endCol, CONFIG.IMPORT.targetSheetName]);
    }

    for (let i = 0; i < foundAccessFormulas.length; i++) {
      const current = foundAccessFormulas[i];
      const cellAddress = accessSheet.getRange(current.row, 4).getA1Notation();
      backupData.push([cellAddress, "'" + current.formula, current.row, 4, 4, CONFIG.IMPORT.accessSheetName]);
    }

    let backupSheet = ss.getSheetByName(CONFIG.IMPORT.backupSheetName);
    if (!backupSheet) {
      backupSheet = ss.insertSheet(CONFIG.IMPORT.backupSheetName);
      backupSheet.hideSheet();
    } else {
      backupSheet.clear();
    }
    
    backupSheet.getRange(1, 1, backupData.length, 6).setValues(backupData);
    
    if (foundFormulas.length > 0) {
      const rowsToFlatten = lastRow - CONFIG.IMPORT.anchorRowStart + 1;
      const freezeRange = sheet.getRange(CONFIG.IMPORT.anchorRowStart, 1, rowsToFlatten, lastCol);
      freezeRange.setValues(freezeRange.getValues());
    }

    for (let i = 0; i < foundAccessFormulas.length; i++) {
      const current = foundAccessFormulas[i];
      accessSheet.getRange(current.row, 4).setValue(current.value);
    }
    
    const totalFrozen = foundFormulas.length + foundAccessFormulas.length;
    sheet.getRange(CONFIG.IMPORT.statusCell).setValue('🥶');
    console.log(`Successfully froze ${totalFrozen} formula(s).`);
    ss.toast(`Successfully froze ${totalFrozen} formula(s).`, 'Typeless');
  },

  /**
   * PHASE B: Thaw formulas and surgically clear their owned columns
   */
  thawImportSheet: function() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const sheet = ss.getSheetByName(CONFIG.IMPORT.targetSheetName);
    const backupSheet = ss.getSheetByName(CONFIG.IMPORT.backupSheetName);
    
    if (!sheet || !backupSheet) {
      console.log("Missing 'import' or backup sheet. Cannot thaw.");
      ss.toast("Error: Missing 'import' or backup sheet.", "Typeless");
      return;
    }
    
    const backupData = backupSheet.getDataRange().getValues();
    if (backupData.length <= 1) return; 
    
    const headers = backupData[0].map(h => String(h).trim().toLowerCase());
    const sheetColIdx = headers.indexOf('sheet');
    const accessSheet = ss.getSheetByName(CONFIG.IMPORT.accessSheetName);
    const maxRows = sheet.getMaxRows(); 
    let restoreCount = 0;

    for (let i = 1; i < backupData.length; i++) {
      const cellAddress = backupData[i][0];
      let formulaString = backupData[i][1].toString();
      
      if (formulaString.startsWith("'")) {
        formulaString = formulaString.substring(1);
      }

      const targetSheetName = (sheetColIdx !== -1 && backupData[i][sheetColIdx])
        ? String(backupData[i][sheetColIdx]).trim()
        : CONFIG.IMPORT.targetSheetName;

      if (targetSheetName === CONFIG.IMPORT.accessSheetName) {
        if (accessSheet) {
          accessSheet.getRange(cellAddress).setFormula(formulaString);
          restoreCount++;
        }
      } else {
        // Read the specific row and column bounds for this formula
        const startRow = parseInt(backupData[i][2]);
        const startCol = parseInt(backupData[i][3]);
        const endCol = parseInt(backupData[i][4]);
        const numCols = endCol - startCol + 1;
        
        // SURGICAL CLEAR: Now starts dynamically at Row 6 OR Row 7
        const rowsToClear = maxRows - startRow + 1;
        sheet.getRange(startRow, startCol, rowsToClear, numCols).clearContent();
        
        sheet.getRange(cellAddress).setFormula(formulaString);
        restoreCount++;
      }
    }
    
    backupSheet.clear();
    sheet.getRange(CONFIG.IMPORT.statusCell).setValue('🫠');
    console.log(`Successfully thawed ${restoreCount} formula(s).`);
    ss.toast(`Successfully thawed ${restoreCount} formula(s).`, 'Typeless');
  },

  /**
   * Freezes the attendance sheet and its associated access sheet cell into a dedicated backup sheet.
   */
  freezeAttendance: function() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const attSheet = ss.getSheetByName(CONFIG.ATTENDANCE.targetSheetName);

    if (!attSheet) {
      console.log(`Sheet "${CONFIG.ATTENDANCE.targetSheetName}" not found.`);
      ss.toast(`Error: Sheet "${CONFIG.ATTENDANCE.targetSheetName}" not found.`, 'Typeless');
      return;
    }

    const attFormula = attSheet.getRange(CONFIG.ATTENDANCE.formulaCell).getFormula();
    const accessSheet = ss.getSheetByName(CONFIG.ATTENDANCE.accessSheetName);
    let accessFormula = '';
    let accessValue = '';

    if (accessSheet) {
      const accessRange = accessSheet.getRange(CONFIG.ATTENDANCE.accessCell);
      accessFormula = accessRange.getFormula();
      accessValue = accessRange.getValue();
    }

    if (attFormula === '' && accessFormula === '') {
      console.log('No attendance formulas found to freeze.');
      ss.toast('No attendance formulas found to freeze.', 'Typeless');
      return;
    }

    const backupData = [['Cell', 'Formula', 'Range', 'Sheet']];

    if (attFormula !== '') {
      backupData.push([
        CONFIG.ATTENDANCE.formulaCell,
        "'" + attFormula,
        CONFIG.ATTENDANCE.dataRange,
        CONFIG.ATTENDANCE.targetSheetName
      ]);
    }

    if (accessFormula !== '') {
      backupData.push([
        CONFIG.ATTENDANCE.accessCell,
        "'" + accessFormula,
        CONFIG.ATTENDANCE.accessCell,
        CONFIG.ATTENDANCE.accessSheetName
      ]);
    }

    let backupSheet = ss.getSheetByName(CONFIG.ATTENDANCE.backupSheetName);
    if (!backupSheet) {
      backupSheet = ss.insertSheet(CONFIG.ATTENDANCE.backupSheetName);
      backupSheet.hideSheet();
    } else {
      backupSheet.clear();
    }

    backupSheet.getRange(1, 1, backupData.length, 4).setValues(backupData);

    if (attFormula !== '') {
      const dataRange = attSheet.getRange(CONFIG.ATTENDANCE.dataRange);
      dataRange.setValues(dataRange.getValues());
    }

    if (accessFormula !== '') {
      accessSheet.getRange(CONFIG.ATTENDANCE.accessCell).setValue(accessValue);
    }

    const totalFrozen = backupData.length - 1;
    attSheet.getRange(CONFIG.ATTENDANCE.statusCell).setValue('🥶');
    console.log(`Successfully froze ${totalFrozen} attendance formula(s).`);
    ss.toast(`Successfully froze ${totalFrozen} attendance formula(s).`, 'Typeless');
  },

  /**
   * Restores the attendance sheet and its associated access sheet cell from the attendance backup sheet.
   */
  thawAttendance: function() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const attSheet = ss.getSheetByName(CONFIG.ATTENDANCE.targetSheetName);
    const backupSheet = ss.getSheetByName(CONFIG.ATTENDANCE.backupSheetName);

    if (!attSheet || !backupSheet) {
      console.log("Missing 'att' or attendance backup sheet. Cannot thaw.");
      ss.toast("Error: Missing 'att' or attendance backup sheet.", 'Typeless');
      return;
    }

    const backupData = backupSheet.getDataRange().getValues();
    if (backupData.length <= 1) return;

    const accessSheet = ss.getSheetByName(CONFIG.ATTENDANCE.accessSheetName);
    let restoreCount = 0;

    for (let i = 1; i < backupData.length; i++) {
      const cellAddress = backupData[i][0];
      let formulaString = String(backupData[i][1]);

      if (formulaString.startsWith("'")) {
        formulaString = formulaString.substring(1);
      }

      const rangeAddress = backupData[i][2];
      const targetSheetName = String(backupData[i][3]).trim();

      if (targetSheetName === CONFIG.ATTENDANCE.accessSheetName) {
        if (accessSheet) {
          accessSheet.getRange(cellAddress).setFormula(formulaString);
          restoreCount++;
        }
      } else {
        attSheet.getRange(rangeAddress).clearContent();
        attSheet.getRange(cellAddress).setFormula(formulaString);
        restoreCount++;
      }
    }

    backupSheet.clear();
    attSheet.getRange(CONFIG.ATTENDANCE.statusCell).setValue('🫠');
    console.log(`Successfully thawed ${restoreCount} attendance formula(s).`);
    ss.toast(`Successfully thawed ${restoreCount} attendance formula(s).`, 'Typeless');
  },

  /**
   * Main loop to gather subject codes and clone the template for each.
   * @private
   */
  _generateSubjectSheets: function() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    
    // 1. Determine the dynamic header for the subject name based on the Key Stage
    const ksRange = ss.getRangeByName(CONFIG.SCOPE.keyStage);
    if (!ksRange) {
      SpreadsheetApp.getUi().alert('Error', `Could not find the named range "${CONFIG.SCOPE.keyStage}".`, SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    }
    
    let ksVal = String(ksRange.getValue()).trim();
    if (ksVal.toUpperCase().startsWith('KS')) {
      ksVal = ksVal.substring(2);
    }
    const expectedNameHeader = ('nameks' + ksVal).toLowerCase();

    // 2. Dynamically retrieve the subject details range using our Config file
    const rangeName = CONFIG.SCOPE.subjectDetailsRange;
    const subjectRange = ss.getRangeByName(rangeName);
    
    if (!subjectRange) {
      SpreadsheetApp.getUi().alert('Error', `Could not find the named range "${rangeName}".`, SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    }

    const data = subjectRange.getValues();
    
    if (data.length < 2) return; 

    // 3. Find the dynamic indices of the 'code' and target 'name' columns
    const headers = data[0].map(h => String(h).toLowerCase().trim());
    const codeColIdx = headers.indexOf('code');
    const nameColIdx = headers.indexOf(expectedNameHeader);

    if (codeColIdx === -1) {
      SpreadsheetApp.getUi().alert('Error', 'Could not find a column headed "code" in the subject details range.', SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    }
    if (nameColIdx === -1) {
      SpreadsheetApp.getUi().alert('Error', `Could not find a column headed "${expectedNameHeader}" in the subject details range.`, SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    }

    // 4. Extract the subject details (codes and names), skipping the header row
    const subjects = [];
    for (let i = 1; i < data.length; i++) {
      const code = data[i][codeColIdx];
      const name = data[i][nameColIdx];
      if (code) {
        subjects.push({
          code: String(code).trim(),
          name: String(name).trim()
        });
      }
    }

    const templateSheet = ss.getSheetByName('_Xx');
    if (!templateSheet) {
      SpreadsheetApp.getUi().alert('Error', 'Template sheet "_Xx" not found.', SpreadsheetApp.getUi().ButtonSet.OK);
      return;
    }

    const templateProtections = templateSheet.getProtections(SpreadsheetApp.ProtectionType.SHEET);
    const templateProtection = templateProtections.length > 0 ? templateProtections[0] : null;

    // Filter to find only the sheets that need to be created
    const sheetsToCreate = subjects.filter(subject => !ss.getSheetByName(subject.code));
    const totalSheets = sheetsToCreate.length;

    if (totalSheets === 0) {
      ss.toast('All subject sheets already exist. Setup complete.', 'Typeless Setup');
      return;
    }

    let successCount = 0;

    // Iterate through the filtered list and update the progress toast
    sheetsToCreate.forEach((subject, index) => {
      // The '10' parameter tells the toast to linger for up to 10 seconds, which bridges the gap until the next loop overrides it.
      ss.toast(`Generating sheet ${index + 1} of ${totalSheets} (${subject.code})...`, 'Setup Progress', 10);
      
      this._cloneTemplateForSubject(ss, templateSheet, templateProtection, subject);
      successCount++;
    });

    ss.toast(`Setup complete. ${successCount} sheets successfully generated.`, 'Typeless Setup', 5);
  },

  /**
   * Clones the template sheet, renames it, and applies protections.
   * @private
   */
  _cloneTemplateForSubject: function(ss, templateSheet, templateProtection, subject) {
    const newSheet = templateSheet.copyTo(ss).setName(subject.code);
    newSheet.getRange(2, 4).setValue(subject.name);
    
    // Inject the full subject name into the newly duplicated named range
    const nameRangeStr = `${subject.code}!${CONFIG.SCOPE.targetSubjectNameRange}`;
    const targetNameRange = ss.getRangeByName(nameRangeStr);
    
    if (targetNameRange) {
      targetNameRange.setValue(subject.name);
    }

    if (templateProtection) {
      const newSheetProtection = newSheet.protect();
      newSheetProtection.setDescription(templateProtection.getDescription());
      newSheetProtection.setWarningOnly(templateProtection.isWarningOnly());

      const unprotectedRanges = templateProtection.getUnprotectedRanges();
      const newUnprotectedRanges = unprotectedRanges.map(range => {
        return newSheet.getRange(range.getA1Notation());
      });
      
      newSheetProtection.setUnprotectedRanges(newUnprotectedRanges);
    }

    newSheet.showSheet();
    SpreadsheetApp.flush();
  }

};
