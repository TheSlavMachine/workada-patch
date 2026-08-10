/**
 * Workada expandable-contributor patch.
 *
 * Existing tracker installation:
 * 1. Open Extensions > Apps Script in the tracker.
 * 2. Add this file to the bound project.
 * 3. Run installWorkadaPatch once and approve the requested permission.
 * 4. Reload the spreadsheet. Use the Tracker menu to add, offboard, cancel, restore,
 *    or review hidden offboarded contributors.
 *
 * Offboarding is reversible. It preserves contributor tabs, roster rows,
 * metrics rows, and historical data.
 */

const WORKADA_PATCH = Object.freeze({
  version: '2.2.0',
  templateSheet: '_Contributor Template',
  offboardingLogSheet: '_Offboarding Log',
  startSheet: 'Start Here',
  rosterSheet: 'Pod Roster',
  logSheet: 'Weekly Metrics Log',
  summarySheet: 'Pod Summary',
  menuName: 'Tracker',
  reportingStatusHeader: '_Reporting Status',
  reportingActive: 'Active',
  reportingOffboarded: 'Offboarded',
});

const WORKADA_OFFBOARDING_LOG_HEADERS = Object.freeze([
  'Timestamp',
  'Action',
  'Contributor Name',
  'Email',
  'Contributor Sheet',
  'Sheet ID',
  'Roster Row',
  'Metrics Row',
  'Previous Stage',
  'New Stage',
  'Restore Stage',
  'Performed By',
  'Note',
]);

const WORKADA_CONTRIBUTOR_SCHEMAS = Object.freeze([
  Object.freeze({
    key: 'gs-score',
    headers: Object.freeze([
      'Week',
      'Attempts',
      'Productive Hours',
      'Hours Worked',
      'Productivity %',
      'Avg Score',
      'Defect Rate',
      'GS Score',
      'Trend vs last week',
      'Notes',
    ]),
  }),
  Object.freeze({
    key: 'standard',
    headers: Object.freeze([
      'Week',
      'Attempts',
      'Productive Hours',
      'Hours Worked',
      'Productivity %',
      'Avg Score',
      'Defect Rate',
      'Trend vs last week',
      'Notes',
    ]),
  }),
]);

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  const offboardedRecordsMenu = ui.createMenu('Offboarded Records')
    .addItem('Show Offboarded Contributors', 'showWorkadaOffboardedContributors')
    .addItem('Hide Offboarded Contributors', 'hideWorkadaOffboardedContributors')
    .addSeparator()
    .addItem('View Offboarding Log', 'viewWorkadaOffboardingLog')
    .addItem('Hide Offboarding Log', 'hideWorkadaOffboardingLog');

  ui
    .createMenu(WORKADA_PATCH.menuName)
    .addItem('Add Contributor', 'addWorkadaContributor')
    .addSeparator()
    .addItem('Begin Offboarding (recommended)', 'beginWorkadaOffboarding')
    .addItem('Cancel Offboarding', 'cancelWorkadaOffboarding')
    .addItem('Finalize Offboarding', 'finalizeWorkadaOffboarding')
    .addItem('Restore Selected Contributor', 'restoreWorkadaContributor')
    .addSubMenu(offboardedRecordsMenu)
    .addSeparator()
    .addItem('Install / Repair Patch', 'installWorkadaPatch')
    .addToUi();
}

/**
 * One-time, idempotent migration for an existing Workada tracker.
 */
function installWorkadaPatch() {
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);

  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const core = getCoreSheets_(ss);
    const contributorSheets = getContributorSheets_(ss);

    if (contributorSheets.length === 0) {
      throw new Error(
        'No compatible Workada contributor tabs were found. The patch supports ' +
        'both the original layout and the newer layout with GS Score. No changes were made.'
      );
    }

    ensureContributorTemplate_(ss, contributorSheets);
    const reportingStatusColumn = ensureReportingStatusColumn_(core.log);
    ensureOffboardingLog_(ss);
    makeSummaryExpandable_(core.summary, core.roster, core.log, reportingStatusColumn);
    setFinalizedOffboardedRowsHidden_(ss, core, true);
    extendTrackerConditionalFormatting_(core.roster, core.log);
    updateStartHereInstructions_(ss);

    PropertiesService.getDocumentProperties()
      .setProperty('WORKADA_EXPANDABLE_CONTRIBUTORS_PATCH', WORKADA_PATCH.version);

    SpreadsheetApp.flush();
    onOpen();
    ss.toast('Expandable contributor patch installed.', 'Workada Tracker', 5);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Creates the next clean contributor tab and its matching roster/log rows.
 * The leader can keep using the current workflow: rename the new tab and edit A1.
 */
function addWorkadaContributor() {
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);

  let ss;
  let newSheet = null;
  let rosterTarget = null;
  let logTarget = null;

  try {
    ss = SpreadsheetApp.getActiveSpreadsheet();
    const core = getCoreSheets_(ss);
    const contributorSheets = getContributorSheets_(ss);

    if (contributorSheets.length === 0) {
      throw new Error(
        'No compatible Workada contributor tabs were found. The patch supports ' +
        'both the original layout and the newer layout with GS Score.'
      );
    }

    const template = ensureContributorTemplate_(ss, contributorSheets);
    const reportingStatusColumn = ensureReportingStatusColumn_(core.log);
    makeSummaryExpandable_(core.summary, core.roster, core.log, reportingStatusColumn);
    extendTrackerConditionalFormatting_(core.roster, core.log);

    const contributorNumber = nextContributorNumber_(ss, contributorSheets.length + 1);
    const sheetName = `Contributor ${contributorNumber}`;
    const quotedSheetName = quoteSheetName_(sheetName);

    const rosterRow = core.roster.getLastRow() + 1;
    const logRow = core.log.getLastRow() + 1;

    assertBlankRow_(core.roster, rosterRow, 10, 'Pod Roster');
    const metricsLayout = getWeeklyMetricsLayout_(core.log);
    const logWidth = Math.max(reportingStatusColumn, metricsLayout.lastDataColumn);
    assertBlankRow_(core.log, logRow, logWidth, 'Weekly Metrics Log');

    newSheet = template.copyTo(ss).setName(sheetName).showSheet();
    newSheet.getRange('A1').setValue(sheetName);

    rosterTarget = core.roster.getRange(rosterRow, 1, 1, 10);
    copyRowStructure_(core.roster, Math.max(3, rosterRow - 1), rosterTarget);
    rosterTarget.clearContent();
    writeRosterRow_(core.roster, rosterRow, quotedSheetName);

    logTarget = core.log.getRange(logRow, 1, 1, logWidth);
    copyRowStructure_(core.log, Math.max(2, logRow - 1), logTarget);
    logTarget.clearContent();
    writeMetricsRow_(
      core.log,
      logRow,
      contributorNumber,
      quotedSheetName,
      getContributorSchema_(newSheet)
    );
    core.log.getRange(logRow, reportingStatusColumn)
      .setValue(WORKADA_PATCH.reportingActive);
    if (core.roster.isRowHiddenByUser(rosterRow)) core.roster.showRows(rosterRow, 1);
    if (core.log.isRowHiddenByUser(logRow)) core.log.showRows(logRow, 1);

    ss.setActiveSheet(newSheet);
    ss.moveActiveSheet(ss.getNumSheets());
    SpreadsheetApp.flush();
    ss.toast(`${sheetName} is ready. Rename the tab and enter the name in A1 as usual.`, 'Workada Tracker', 7);
  } catch (error) {
    // The new row/tab contains no user data yet, so a failed add can be safely rolled back.
    if (rosterTarget) rosterTarget.clearContent();
    if (logTarget) logTarget.clearContent();
    if (ss && newSheet) ss.deleteSheet(newSheet);
    throw error;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Recommended first step. Records the contributor's current stage before
 * changing it to Offboarding, which allows a precise restore later.
 */
function beginWorkadaOffboarding() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  let snapshot;

  withWorkadaDocumentLock_(function() {
    const core = getCoreSheets_(ss);
    prepareOffboardingInfrastructure_(ss, core);
    snapshot = getSelectedRosterContributor_(ss, core);

    if (snapshot.stage === 'Offboarded') {
      throw new Error('This contributor is already marked Offboarded. Use Restore Selected Contributor.');
    }
    if (snapshot.stage === 'Offboarding') {
      throw new Error('This contributor is already in Offboarding. Use Finalize Offboarding when ready.');
    }
    if (snapshot.reportingStatus === WORKADA_PATCH.reportingOffboarded) {
      throw new Error('This contributor is already excluded from reporting. Use Restore Selected Contributor.');
    }
  });

  const response = ui.alert(
    'Begin offboarding',
    `Begin offboarding ${snapshot.name}\n${snapshot.email}\n\n` +
      'This changes Stage to Offboarding, but the contributor will remain on the dashboard. ' +
      'Finalization is a separate step.',
    ui.ButtonSet.YES_NO
  );
  if (response !== ui.Button.YES) return;

  withWorkadaDocumentLock_(function() {
    const core = getCoreSheets_(ss);
    prepareOffboardingInfrastructure_(ss, core);
    const current = getRosterContributorAtRow_(ss, core, snapshot.rosterRow);
    assertSameContributor_(snapshot, current);

    if (current.stage !== snapshot.stage) {
      throw new Error('The contributor Stage changed while the confirmation was open. No changes were made.');
    }

    const restoreStage = current.stage || 'Onboarding';
    const stageCell = core.roster.getRange(current.rosterRow, 4);

    try {
      stageCell.setValue('Offboarding');
      appendOffboardingEvent_(ss, current, {
        action: 'Offboarding started',
        previousStage: current.stage,
        newStage: 'Offboarding',
        restoreStage: restoreStage,
        note: 'Contributor remains included in reporting until offboarding is finalized.',
      });
      SpreadsheetApp.flush();
    } catch (error) {
      stageCell.setValue(current.stage);
      SpreadsheetApp.flush();
      throw error;
    }
  });

  ss.toast(
    `${snapshot.name} is marked Offboarding and remains on the dashboard.`,
    'Workada Tracker',
    7
  );
}

/**
 * Cancels a pending offboarding that was started through this patch. The
 * contributor never left reporting, so only the recorded prior Stage changes.
 */
function cancelWorkadaOffboarding() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  let snapshot;
  let restoreStage;

  withWorkadaDocumentLock_(function() {
    const core = getCoreSheets_(ss);
    prepareOffboardingInfrastructure_(ss, core);
    snapshot = getSelectedRosterContributor_(ss, core);

    if (snapshot.stage !== 'Offboarding') {
      if (
        snapshot.stage === 'Offboarded' ||
        snapshot.reportingStatus === WORKADA_PATCH.reportingOffboarded
      ) {
        throw new Error(
          'This contributor has already been finalized. Use Restore Selected Contributor instead.'
        );
      }
      throw new Error('The selected contributor is not currently in Offboarding.');
    }
    if (snapshot.reportingStatus === WORKADA_PATCH.reportingOffboarded) {
      throw new Error(
        'This contributor has already been removed from reporting. Use Restore Selected Contributor instead.'
      );
    }

    restoreStage = findRestoreStageForCancel_(
      ensureOffboardingLog_(ss),
      snapshot.sheetId
    );
    if (!restoreStage) {
      throw new Error(
        'The previous Stage was not recorded because Offboarding was selected manually. ' +
        'Change the Stage dropdown back manually, or use Begin Offboarding for future cases.'
      );
    }
  });

  const response = ui.alert(
    'Cancel offboarding',
    `Cancel offboarding for ${snapshot.name}\n${snapshot.email}\n\n` +
      `Stage will be restored to ${restoreStage}. The contributor will remain on the dashboard.`,
    ui.ButtonSet.YES_NO
  );
  if (response !== ui.Button.YES) {
    ss.toast('Cancel action stopped. No contributor data changed.', 'Workada Tracker', 5);
    return;
  }

  withWorkadaDocumentLock_(function() {
    const core = getCoreSheets_(ss);
    prepareOffboardingInfrastructure_(ss, core);
    const current = getRosterContributorAtRow_(ss, core, snapshot.rosterRow);
    assertSameContributor_(snapshot, current);

    if (
      current.stage !== 'Offboarding' ||
      current.reportingStatus === WORKADA_PATCH.reportingOffboarded
    ) {
      throw new Error('The contributor state changed while the confirmation was open. No changes were made.');
    }

    const currentRestoreStage = findRestoreStageForCancel_(
      ensureOffboardingLog_(ss),
      current.sheetId
    );
    if (!currentRestoreStage || currentRestoreStage !== restoreStage) {
      throw new Error('The offboarding history changed while the confirmation was open. No changes were made.');
    }

    const stageCell = core.roster.getRange(current.rosterRow, 4);

    try {
      stageCell.setValue(restoreStage);
      appendOffboardingEvent_(ss, current, {
        action: 'Offboarding cancelled',
        previousStage: 'Offboarding',
        newStage: restoreStage,
        restoreStage: restoreStage,
        note: 'Pending offboarding cancelled; contributor remained in dashboard reporting.',
      });
      SpreadsheetApp.flush();
    } catch (error) {
      stageCell.setValue('Offboarding');
      SpreadsheetApp.flush();
      throw error;
    }
  });

  ss.toast(
    `${snapshot.name}'s offboarding was cancelled. Stage restored to ${restoreStage}.`,
    'Workada Tracker',
    7
  );
}

/**
 * Finalizes an Offboarding row after an exact typed confirmation. This is the
 * only function that removes a contributor from dashboard reporting.
 */
function finalizeWorkadaOffboarding() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  let snapshot;

  withWorkadaDocumentLock_(function() {
    const core = getCoreSheets_(ss);
    prepareOffboardingInfrastructure_(ss, core);
    snapshot = getSelectedRosterContributor_(ss, core);

    if (snapshot.stage !== 'Offboarding') {
      throw new Error(
        'Stage must be Offboarding before finalization. Use Begin Offboarding or change the Stage first.'
      );
    }
    if (snapshot.reportingStatus === WORKADA_PATCH.reportingOffboarded) {
      throw new Error('This contributor has already been finalized as offboarded.');
    }
  });

  const response = ui.prompt(
    'Finalize offboarding',
    `You are about to offboard ${snapshot.name}\n${snapshot.email}\n\n` +
      'This will remove the contributor from Pod Summary and the active contributor count. ' +
      'Their Pod Roster row, Weekly Metrics Log row, and contributor tab will be hidden. ' +
      'Historical data will be preserved.\n\nType OFFBOARD to continue.',
    ui.ButtonSet.OK_CANCEL
  );

  if (
    response.getSelectedButton() !== ui.Button.OK ||
    response.getResponseText().trim() !== 'OFFBOARD'
  ) {
    ss.toast('Offboarding was cancelled. No contributor data changed.', 'Workada Tracker', 5);
    return;
  }

  withWorkadaDocumentLock_(function() {
    const core = getCoreSheets_(ss);
    prepareOffboardingInfrastructure_(ss, core);
    const current = getRosterContributorAtRow_(ss, core, snapshot.rosterRow);
    assertSameContributor_(snapshot, current);

    if (current.stage !== 'Offboarding') {
      throw new Error('The contributor Stage changed while the confirmation was open. No changes were made.');
    }
    if (current.reportingStatus === WORKADA_PATCH.reportingOffboarded) {
      throw new Error('This contributor has already been finalized as offboarded.');
    }

    const auditLog = ensureOffboardingLog_(ss);
    const restoreStage = findRestoreStageForFinalize_(auditLog, current.sheetId);
    const stageCell = core.roster.getRange(current.rosterRow, 4);
    const reportingCell = core.log.getRange(
      current.metricsRow,
      current.reportingStatusColumn
    );
    const previousReportingStatus = current.reportingStatus || WORKADA_PATCH.reportingActive;
    const sheetWasHidden = current.contributorSheet.isSheetHidden();
    const rosterRowWasHidden = core.roster.isRowHiddenByUser(current.rosterRow);
    const metricsRowWasHidden = core.log.isRowHiddenByUser(current.metricsRow);
    let hidSheet = false;
    let hidRosterRow = false;
    let hidMetricsRow = false;

    try {
      stageCell.setValue('Offboarded');
      reportingCell.setValue(WORKADA_PATCH.reportingOffboarded);
      if (!sheetWasHidden) {
        current.contributorSheet.hideSheet();
        hidSheet = true;
      }
      if (!rosterRowWasHidden) {
        core.roster.hideRows(current.rosterRow, 1);
        hidRosterRow = true;
      }
      if (!metricsRowWasHidden) {
        core.log.hideRows(current.metricsRow, 1);
        hidMetricsRow = true;
      }

      appendOffboardingEvent_(ss, current, {
        action: 'Offboarding finalized',
        previousStage: 'Offboarding',
        newStage: 'Offboarded',
        restoreStage: restoreStage,
        note: restoreStage === 'Offboarding'
          ? 'Offboarding was started through the Stage dropdown, so the earlier active stage was not recorded.'
          : 'Contributor removed from active reporting; roster row, metrics row, and tab hidden; history preserved.',
      });
      SpreadsheetApp.flush();
    } catch (error) {
      stageCell.setValue('Offboarding');
      reportingCell.setValue(previousReportingStatus);
      if (hidSheet) current.contributorSheet.showSheet();
      if (hidRosterRow) core.roster.showRows(current.rosterRow, 1);
      if (hidMetricsRow) core.log.showRows(current.metricsRow, 1);
      SpreadsheetApp.flush();
      throw error;
    }
  });

  ss.toast(
    `${snapshot.name} is offboarded. The contributor can be restored from the Tracker menu.`,
    'Workada Tracker',
    8
  );
}

/**
 * Restores a contributor who was finalized by this patch. Reporting resumes,
 * the contributor tab and active tracker rows are shown, and the recorded prior
 * stage is restored when it is available.
 */
function restoreWorkadaContributor() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const ui = SpreadsheetApp.getUi();
  let snapshot;
  let restoreStage;

  withWorkadaDocumentLock_(function() {
    const core = getCoreSheets_(ss);
    prepareOffboardingInfrastructure_(ss, core);
    snapshot = getSelectedRosterContributor_(ss, core);

    if (snapshot.stage !== 'Offboarded') {
      throw new Error('The selected contributor is not marked Offboarded.');
    }
    if (snapshot.reportingStatus !== WORKADA_PATCH.reportingOffboarded) {
      throw new Error(
        'This row was not finalized by the offboarding script. Change the Stage dropdown back manually; ' +
        'the contributor is still included in reporting.'
      );
    }

    restoreStage = findRestoreStageForRestore_(
      ensureOffboardingLog_(ss),
      snapshot.sheetId
    );
  });

  const response = ui.prompt(
    'Restore contributor',
    `Restore ${snapshot.name}\n${snapshot.email}\n\n` +
      `The contributor tab and active tracker rows will be shown, and reporting will resume. ` +
      `Stage will be set to ${restoreStage}.\n\n` +
      'Type RESTORE to continue.',
    ui.ButtonSet.OK_CANCEL
  );

  if (
    response.getSelectedButton() !== ui.Button.OK ||
    response.getResponseText().trim() !== 'RESTORE'
  ) {
    ss.toast('Restore was cancelled. No contributor data changed.', 'Workada Tracker', 5);
    return;
  }

  withWorkadaDocumentLock_(function() {
    const core = getCoreSheets_(ss);
    prepareOffboardingInfrastructure_(ss, core);
    const current = getRosterContributorAtRow_(ss, core, snapshot.rosterRow);
    assertSameContributor_(snapshot, current);

    if (
      current.stage !== 'Offboarded' ||
      current.reportingStatus !== WORKADA_PATCH.reportingOffboarded
    ) {
      throw new Error('The contributor state changed while the confirmation was open. No changes were made.');
    }

    const currentRestoreStage = findRestoreStageForRestore_(
      ensureOffboardingLog_(ss),
      current.sheetId
    );
    if (currentRestoreStage !== restoreStage) {
      throw new Error('The offboarding history changed while the confirmation was open. No changes were made.');
    }

    const stageCell = core.roster.getRange(current.rosterRow, 4);
    const reportingCell = core.log.getRange(
      current.metricsRow,
      current.reportingStatusColumn
    );
    const sheetWasHidden = current.contributorSheet.isSheetHidden();
    const rosterRowWasHidden = core.roster.isRowHiddenByUser(current.rosterRow);
    const metricsRowWasHidden = core.log.isRowHiddenByUser(current.metricsRow);

    try {
      stageCell.setValue(restoreStage);
      reportingCell.setValue(WORKADA_PATCH.reportingActive);
      if (sheetWasHidden) current.contributorSheet.showSheet();
      if (rosterRowWasHidden) core.roster.showRows(current.rosterRow, 1);
      if (metricsRowWasHidden) core.log.showRows(current.metricsRow, 1);

      appendOffboardingEvent_(ss, current, {
        action: 'Contributor restored',
        previousStage: 'Offboarded',
        newStage: restoreStage,
        restoreStage: restoreStage,
        note: restoreStage === 'Offboarding'
          ? 'Earlier active stage was unavailable. Pod leader should choose the correct active Stage.'
          : 'Contributor returned to active reporting; roster row, metrics row, and tab shown.',
      });
      SpreadsheetApp.flush();
    } catch (error) {
      stageCell.setValue('Offboarded');
      reportingCell.setValue(WORKADA_PATCH.reportingOffboarded);
      if (sheetWasHidden && !current.contributorSheet.isSheetHidden()) {
        current.contributorSheet.hideSheet();
      }
      if (rosterRowWasHidden && !core.roster.isRowHiddenByUser(current.rosterRow)) {
        core.roster.hideRows(current.rosterRow, 1);
      }
      if (metricsRowWasHidden && !core.log.isRowHiddenByUser(current.metricsRow)) {
        core.log.hideRows(current.metricsRow, 1);
      }
      SpreadsheetApp.flush();
      throw error;
    }
  });

  ss.toast(`${snapshot.name} has been restored to reporting.`, 'Workada Tracker', 7);
}

/**
 * Reveals finalized contributors in Pod Roster and Weekly Metrics Log so a pod
 * leader can review or restore them. Individual contributor tabs stay hidden.
 */
function showWorkadaOffboardedContributors() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let count = 0;

  withWorkadaDocumentLock_(function() {
    const core = getCoreSheets_(ss);
    prepareOffboardingInfrastructure_(ss, core);
    count = setFinalizedOffboardedRowsHidden_(ss, core, false);
  });

  ss.setActiveSheet(ss.getSheetByName(WORKADA_PATCH.rosterSheet));
  ss.toast(
    count
      ? `${count} offboarded contributor record${count === 1 ? '' : 's'} shown. Contributor tabs remain hidden.`
      : 'No finalized offboarded contributors were found.',
    'Workada Tracker',
    7
  );
}

/**
 * Returns finalized contributors to the active-only view. No data is deleted.
 */
function hideWorkadaOffboardedContributors() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let count = 0;

  withWorkadaDocumentLock_(function() {
    const core = getCoreSheets_(ss);
    prepareOffboardingInfrastructure_(ss, core);
    count = setFinalizedOffboardedRowsHidden_(ss, core, true);
  });

  ss.toast(
    count
      ? `${count} offboarded contributor record${count === 1 ? '' : 's'} hidden.`
      : 'No finalized offboarded contributors were found.',
    'Workada Tracker',
    6
  );
}

function viewWorkadaOffboardingLog() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let auditLog;

  withWorkadaDocumentLock_(function() {
    auditLog = ensureOffboardingLog_(ss);
    if (auditLog.isSheetHidden()) auditLog.showSheet();
  });

  ss.setActiveSheet(auditLog);
  ss.toast(
    'Offboarding Log shown. Use Tracker → Offboarded Records → Hide Offboarding Log when finished.',
    'Workada Tracker',
    8
  );
}

function hideWorkadaOffboardingLog() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  withWorkadaDocumentLock_(function() {
    const auditLog = ensureOffboardingLog_(ss);
    const fallback = ss.getSheetByName(WORKADA_PATCH.startSheet) ||
      ss.getSheetByName(WORKADA_PATCH.rosterSheet);
    if (ss.getActiveSheet().getSheetId() === auditLog.getSheetId() && fallback) {
      ss.setActiveSheet(fallback);
    }
    if (!auditLog.isSheetHidden()) auditLog.hideSheet();
  });

  ss.toast('Offboarding Log hidden.', 'Workada Tracker', 5);
}

function withWorkadaDocumentLock_(callback) {
  const lock = LockService.getDocumentLock();
  lock.waitLock(30000);
  try {
    return callback();
  } finally {
    lock.releaseLock();
  }
}

function prepareOffboardingInfrastructure_(ss, core) {
  const reportingStatusColumn = ensureReportingStatusColumn_(core.log);
  ensureOffboardingLog_(ss);
  makeSummaryExpandable_(core.summary, core.roster, core.log, reportingStatusColumn);
}

function getSelectedRosterContributor_(ss, core) {
  const activeSheet = ss.getActiveSheet();
  const activeRange = ss.getActiveRange();

  if (!activeSheet || activeSheet.getSheetId() !== core.roster.getSheetId()) {
    throw new Error('Select the contributor\'s row in Pod Roster, then run this action again.');
  }
  if (!activeRange || activeRange.getNumRows() !== 1 || activeRange.getRow() < 3) {
    throw new Error('Select cells from exactly one contributor row in Pod Roster.');
  }

  return getRosterContributorAtRow_(ss, core, activeRange.getRow());
}

function getRosterContributorAtRow_(ss, core, rosterRow) {
  if (rosterRow < 3 || rosterRow > core.roster.getLastRow()) {
    throw new Error('The selected Pod Roster row does not contain a contributor.');
  }

  const rowRange = core.roster.getRange(rosterRow, 1, 1, 10);
  const values = rowRange.getDisplayValues()[0];
  const formulas = rowRange.getFormulas()[0];
  const name = String(values[1] || '').trim();
  const email = String(values[2] || '').trim();
  const stage = String(values[3] || '').trim();

  if (!name || !email) {
    throw new Error('The selected roster row must contain both a contributor name and email.');
  }

  const rosterNameCount = core.roster
    .getRange(3, 2, Math.max(core.roster.getLastRow() - 2, 1), 1)
    .getDisplayValues()
    .filter((row) => String(row[0]).trim() === name)
    .length;
  if (rosterNameCount !== 1) {
    throw new Error(
      `Contributor name "${name}" is not unique in Pod Roster. Resolve the duplicate before offboarding.`
    );
  }

  const contributorSheetName = extractReferencedSheetName_(formulas[1]);
  if (!contributorSheetName) {
    throw new Error(
      `Pod Roster row ${rosterRow} does not contain the expected contributor-tab formula in column B.`
    );
  }

  const contributorSheet = ss.getSheetByName(contributorSheetName);
  if (
    !contributorSheet ||
    contributorSheet.getName() === WORKADA_PATCH.templateSheet ||
    getContributorSchema_(contributorSheet) === null
  ) {
    throw new Error(`The contributor tab linked from Pod Roster row ${rosterRow} could not be verified.`);
  }
  if (String(contributorSheet.getRange('A1').getDisplayValue()).trim() !== name) {
    throw new Error('The contributor tab A1 name does not match the selected Pod Roster row.');
  }

  const metricsRow = findMetricsRowForSheet_(core.log, contributorSheetName, name);
  const reportingStatusColumn = getReportingStatusColumn_(core.log);
  const reportingStatus = String(
    core.log.getRange(metricsRow, reportingStatusColumn).getDisplayValue() ||
      WORKADA_PATCH.reportingActive
  ).trim();
  if (
    reportingStatus !== WORKADA_PATCH.reportingActive &&
    reportingStatus !== WORKADA_PATCH.reportingOffboarded
  ) {
    throw new Error(
      `The internal reporting status for ${name} is invalid. Run Install / Repair Patch before retrying.`
    );
  }

  return {
    rosterRow: rosterRow,
    metricsRow: metricsRow,
    name: name,
    email: email,
    stage: stage,
    reportingStatus: reportingStatus,
    reportingStatusColumn: reportingStatusColumn,
    sheetId: contributorSheet.getSheetId(),
    sheetName: contributorSheetName,
    contributorSheet: contributorSheet,
  };
}

function findMetricsRowForSheet_(log, contributorSheetName, contributorName) {
  const lastRow = log.getLastRow();
  if (lastRow < 2) {
    throw new Error('Weekly Metrics Log does not contain a matching contributor row.');
  }

  const range = log.getRange(2, 2, lastRow - 1, 1);
  const formulas = range.getFormulas();
  const values = range.getDisplayValues();
  const matches = [];

  formulas.forEach((row, index) => {
    if (
      formulaReferencesSheet_(row[0], contributorSheetName) &&
      String(values[index][0]).trim() === contributorName
    ) {
      matches.push(index + 2);
    }
  });

  if (matches.length !== 1) {
    throw new Error(
      `Expected one Weekly Metrics Log row for ${contributorName}, but found ${matches.length}. ` +
      'No changes were made.'
    );
  }
  return matches[0];
}

function extractReferencedSheetName_(formula) {
  const references = getFormulaSheetReferences_(formula);
  return references.length > 0 ? references[0] : '';
}

function formulaReferencesSheet_(formula, sheetName) {
  return getFormulaSheetReferences_(formula).some((reference) => reference === sheetName);
}

function getFormulaSheetReferences_(formula) {
  const text = String(formula || '');
  const references = [];
  const quotedPattern = /'((?:[^']|'')+)'!/g;
  let match;

  while ((match = quotedPattern.exec(text)) !== null) {
    references.push(match[1].replace(/''/g, "'"));
  }

  const withoutQuotedReferences = text.replace(quotedPattern, '');
  const unquotedPattern = /(?:^|[^A-Za-z0-9_'])\b([A-Za-z_][A-Za-z0-9_.]*)!\$?[A-Z]/g;
  while ((match = unquotedPattern.exec(withoutQuotedReferences)) !== null) {
    references.push(match[1]);
  }

  return references;
}

function assertSameContributor_(expected, current) {
  if (
    expected.rosterRow !== current.rosterRow ||
    expected.metricsRow !== current.metricsRow ||
    expected.sheetId !== current.sheetId ||
    expected.name !== current.name ||
    expected.email !== current.email ||
    expected.reportingStatusColumn !== current.reportingStatusColumn ||
    expected.reportingStatus !== current.reportingStatus
  ) {
    throw new Error(
      'The selected contributor changed while the confirmation was open. No changes were made.'
    );
  }
}

/**
 * Finds every contributor whose internal reporting status is Offboarded. The
 * relationship is resolved through the contributor-tab formulas rather than
 * assuming Pod Roster and Weekly Metrics Log rows are still aligned.
 */
function getFinalizedOffboardedContributors_(ss, core) {
  const statusColumn = getReportingStatusColumn_(core.log);
  const logLastRow = core.log.getLastRow();
  if (logLastRow < 2) return [];

  const logRowCount = logLastRow - 1;
  const statuses = core.log.getRange(2, statusColumn, logRowCount, 1).getDisplayValues();
  const logNames = core.log.getRange(2, 2, logRowCount, 1).getDisplayValues();
  const logFormulas = core.log.getRange(2, 2, logRowCount, 1).getFormulas();

  const rosterLastRow = core.roster.getLastRow();
  if (rosterLastRow < 3) {
    if (statuses.some((row) => String(row[0]).trim() === WORKADA_PATCH.reportingOffboarded)) {
      throw new Error('Weekly Metrics Log contains offboarded contributors, but Pod Roster is empty.');
    }
    return [];
  }

  const rosterRowCount = rosterLastRow - 2;
  const rosterNames = core.roster.getRange(3, 2, rosterRowCount, 1).getDisplayValues();
  const rosterFormulas = core.roster.getRange(3, 2, rosterRowCount, 1).getFormulas();
  const rosterRowsBySheet = {};

  rosterFormulas.forEach((row, index) => {
    const sheetName = extractReferencedSheetName_(row[0]);
    if (!sheetName) return;
    if (!rosterRowsBySheet[sheetName]) rosterRowsBySheet[sheetName] = [];
    rosterRowsBySheet[sheetName].push({
      rosterRow: index + 3,
      name: String(rosterNames[index][0]).trim(),
    });
  });

  const finalized = [];
  statuses.forEach((row, index) => {
    if (String(row[0]).trim() !== WORKADA_PATCH.reportingOffboarded) return;

    const metricsRow = index + 2;
    const name = String(logNames[index][0]).trim();
    const sheetName = extractReferencedSheetName_(logFormulas[index][0]);
    const matches = sheetName ? (rosterRowsBySheet[sheetName] || []) : [];

    if (!sheetName || matches.length !== 1) {
      throw new Error(
        `Could not uniquely match offboarded Weekly Metrics Log row ${metricsRow} to Pod Roster. ` +
        'No visibility changes were made.'
      );
    }
    if (!name || matches[0].name !== name) {
      throw new Error(
        `The contributor name on Weekly Metrics Log row ${metricsRow} does not match Pod Roster. ` +
        'No visibility changes were made.'
      );
    }

    const contributorSheet = ss.getSheetByName(sheetName);
    if (!contributorSheet || getContributorSchema_(contributorSheet) === null) {
      throw new Error(
        `The preserved contributor tab for ${name} could not be verified. No visibility changes were made.`
      );
    }

    finalized.push({
      name: name,
      rosterRow: matches[0].rosterRow,
      metricsRow: metricsRow,
      contributorSheet: contributorSheet,
    });
  });

  return finalized;
}

/**
 * Hides or reveals the active-tracker rows for finalized contributors. Tabs
 * remain hidden in both modes and are shown only by Restore Selected Contributor.
 */
function setFinalizedOffboardedRowsHidden_(ss, core, rowsHidden) {
  const contributors = getFinalizedOffboardedContributors_(ss, core);

  contributors.forEach((contributor) => {
    if (!contributor.contributorSheet.isSheetHidden()) {
      contributor.contributorSheet.hideSheet();
    }

    if (rowsHidden) {
      if (!core.roster.isRowHiddenByUser(contributor.rosterRow)) {
        core.roster.hideRows(contributor.rosterRow, 1);
      }
      if (!core.log.isRowHiddenByUser(contributor.metricsRow)) {
        core.log.hideRows(contributor.metricsRow, 1);
      }
    } else {
      if (core.roster.isRowHiddenByUser(contributor.rosterRow)) {
        core.roster.showRows(contributor.rosterRow, 1);
      }
      if (core.log.isRowHiddenByUser(contributor.metricsRow)) {
        core.log.showRows(contributor.metricsRow, 1);
      }
    }
  });

  return contributors.length;
}

function ensureOffboardingLog_(ss) {
  let sheet = ss.getSheetByName(WORKADA_PATCH.offboardingLogSheet);
  let created = false;

  if (!sheet) {
    sheet = ss.insertSheet(WORKADA_PATCH.offboardingLogSheet);
    created = true;
    sheet.getRange(1, 1, 1, WORKADA_OFFBOARDING_LOG_HEADERS.length)
      .setValues([WORKADA_OFFBOARDING_LOG_HEADERS]);
    sheet.getRange(1, 1, 1, WORKADA_OFFBOARDING_LOG_HEADERS.length)
      .setBackground('#274e3f')
      .setFontColor('#ffffff')
      .setFontWeight('bold');
    sheet.setFrozenRows(1);
    sheet.setHiddenGridlines(true);
    sheet.setColumnWidth(1, 150);
    sheet.setColumnWidth(2, 150);
    sheet.setColumnWidth(3, 180);
    sheet.setColumnWidth(4, 220);
    sheet.setColumnWidth(5, 180);
    sheet.setColumnWidth(12, 220);
    sheet.setColumnWidth(13, 380);
  } else {
    const headers = sheet
      .getRange(1, 1, 1, WORKADA_OFFBOARDING_LOG_HEADERS.length)
      .getDisplayValues()[0];
    const isBlank = headers.every((value) => value === '');
    const isCompatible = WORKADA_OFFBOARDING_LOG_HEADERS.every(
      (header, index) => headers[index] === header
    );

    if (isBlank) {
      sheet.getRange(1, 1, 1, WORKADA_OFFBOARDING_LOG_HEADERS.length)
        .setValues([WORKADA_OFFBOARDING_LOG_HEADERS]);
    } else if (!isCompatible) {
      throw new Error(
        `${WORKADA_PATCH.offboardingLogSheet} exists but has an unexpected layout. No changes were made.`
      );
    }
  }

  if (created && !sheet.isSheetHidden()) sheet.hideSheet();
  return sheet;
}

function appendOffboardingEvent_(ss, contributor, event) {
  const sheet = ensureOffboardingLog_(ss);
  const row = sheet.getLastRow() + 1;
  if (row > sheet.getMaxRows()) sheet.insertRowsAfter(sheet.getMaxRows(), 100);

  sheet.getRange(row, 1, 1, WORKADA_OFFBOARDING_LOG_HEADERS.length).setValues([[
    new Date(),
    event.action,
    contributor.name,
    contributor.email,
    contributor.contributorSheet.getName(),
    contributor.sheetId,
    contributor.rosterRow,
    contributor.metricsRow,
    event.previousStage,
    event.newStage,
    event.restoreStage,
    getWorkadaActorEmail_(),
    event.note || '',
  ]]);
  sheet.getRange(row, 1).setNumberFormat('yyyy-mm-dd hh:mm:ss');
}

function getWorkadaActorEmail_() {
  return (
    Session.getActiveUser().getEmail() ||
    Session.getEffectiveUser().getEmail() ||
    'Unavailable'
  );
}

function findRestoreStageForFinalize_(auditLog, sheetId) {
  const rows = getOffboardingAuditRows_(auditLog);
  for (let index = rows.length - 1; index >= 0; index -= 1) {
    const row = rows[index];
    if (String(row[5]) !== String(sheetId)) continue;

    if (row[1] === 'Offboarding started') {
      return normalizeRestoreStage_(row[10] || row[8]);
    }
    if (
      row[1] === 'Contributor restored' ||
      row[1] === 'Offboarding finalized' ||
      row[1] === 'Offboarding cancelled'
    ) break;
  }
  return 'Offboarding';
}

function findRestoreStageForCancel_(auditLog, sheetId) {
  const rows = getOffboardingAuditRows_(auditLog);
  for (let index = rows.length - 1; index >= 0; index -= 1) {
    const row = rows[index];
    if (String(row[5]) !== String(sheetId)) continue;

    if (row[1] === 'Offboarding started') {
      const restoreStage = normalizeRestoreStage_(row[10] || row[8]);
      return restoreStage === 'Offboarding' ? '' : restoreStage;
    }
    if (
      row[1] === 'Contributor restored' ||
      row[1] === 'Offboarding finalized' ||
      row[1] === 'Offboarding cancelled'
    ) break;
  }
  return '';
}

function findRestoreStageForRestore_(auditLog, sheetId) {
  const rows = getOffboardingAuditRows_(auditLog);
  for (let index = rows.length - 1; index >= 0; index -= 1) {
    const row = rows[index];
    if (String(row[5]) !== String(sheetId)) continue;

    if (row[1] === 'Offboarding finalized') {
      return normalizeRestoreStage_(row[10]);
    }
    if (row[1] === 'Contributor restored') break;
  }
  return 'Offboarding';
}

function getOffboardingAuditRows_(auditLog) {
  if (auditLog.getLastRow() < 2) return [];
  return auditLog
    .getRange(2, 1, auditLog.getLastRow() - 1, WORKADA_OFFBOARDING_LOG_HEADERS.length)
    .getDisplayValues();
}

function normalizeRestoreStage_(stage) {
  const value = String(stage || '').trim();
  if (!value || value === 'Offboarded') return 'Offboarding';
  return value;
}

function getCoreSheets_(ss) {
  const roster = ss.getSheetByName(WORKADA_PATCH.rosterSheet);
  const log = ss.getSheetByName(WORKADA_PATCH.logSheet);
  const summary = ss.getSheetByName(WORKADA_PATCH.summarySheet);

  if (!roster || !log || !summary) {
    throw new Error('This is not a compatible Workada tracker. Required tabs are missing.');
  }

  const rosterHeaders = roster.getRange('A2:J2').getDisplayValues()[0];
  const logHeaders = log.getRange('A1:U1').getDisplayValues()[0];
  if (rosterHeaders[1] !== 'Contributor Name' || logHeaders[1] !== 'Contributor') {
    throw new Error('This tracker has an unexpected roster or metrics layout. No changes were made.');
  }

  return { roster, log, summary };
}

function getContributorSheets_(ss) {
  return ss.getSheets().filter((sheet) => {
    if (sheet.getName() === WORKADA_PATCH.templateSheet) return false;
    return getContributorSchema_(sheet) !== null;
  });
}

function getContributorSchema_(sheet) {
  if (sheet.getMaxRows() < 4 || sheet.getMaxColumns() < 9) return null;

  const width = Math.min(sheet.getMaxColumns(), 10);
  const headers = sheet.getRange(4, 1, 1, width)
    .getDisplayValues()[0]
    .map(normalizeWorkadaHeader_);

  return WORKADA_CONTRIBUTOR_SCHEMAS.find((schema) =>
    schema.headers.every((header, index) =>
      headers[index] === normalizeWorkadaHeader_(header)
    )
  ) || null;
}

function normalizeWorkadaHeader_(value) {
  return String(value).trim().replace(/\s+/g, ' ').toLowerCase();
}

function getWeeklyMetricsLayout_(log) {
  const lastColumn = Math.max(log.getLastColumn(), 1);
  const rawHeaders = log.getRange(1, 1, 1, lastColumn).getDisplayValues()[0];
  const headers = rawHeaders.map(normalizeWorkadaHeader_);

  const resolveColumn = function(aliases, label, required) {
    const normalizedAliases = aliases.map(normalizeWorkadaHeader_);
    const matches = [];

    headers.forEach((header, index) => {
      if (normalizedAliases.indexOf(header) !== -1) matches.push(index + 1);
    });

    if (matches.length > 1) {
      throw new Error(
        `Weekly Metrics Log contains more than one ${label} column. No changes were made.`
      );
    }
    if (required && matches.length === 0) {
      throw new Error(
        `Weekly Metrics Log is missing the ${label} column. No changes were made.`
      );
    }
    return matches.length === 1 ? matches[0] : 0;
  };

  const weekColumns = [];
  const seenWeekNumbers = {};
  headers.forEach((header, index) => {
    const match = /^week\s+(\d+)$/.exec(header);
    if (!match) return;

    const number = Number(match[1]);
    if (seenWeekNumbers[number]) {
      throw new Error(
        `Weekly Metrics Log contains more than one Week ${number} column. No changes were made.`
      );
    }
    seenWeekNumbers[number] = true;
    weekColumns.push({ number: number, column: index + 1 });
  });

  weekColumns.sort((left, right) => left.column - right.column);
  if (weekColumns.length === 0) {
    throw new Error('Weekly Metrics Log does not contain any Week columns. No changes were made.');
  }
  weekColumns.forEach((week, index) => {
    if (index > 0 && week.column !== weekColumns[index - 1].column + 1) {
      throw new Error('Weekly Metrics Log Week columns must be adjacent. No changes were made.');
    }
  });

  const nonInternalHeaderColumns = rawHeaders
    .map((header, index) => ({ header: String(header).trim(), column: index + 1 }))
    .filter((item) =>
      item.header && item.header !== WORKADA_PATCH.reportingStatusHeader
    )
    .map((item) => item.column);

  return {
    contributorColumn: resolveColumn(['Contributor'], 'Contributor', true),
    weeksLoggedColumn: resolveColumn(['Weeks Logged'], 'Weeks Logged', true),
    latestProductivityColumn: resolveColumn(
      ['Latest Productivity'],
      'Latest Productivity',
      true
    ),
    latestTrendColumn: resolveColumn(['Latest Trend'], 'Latest Trend', true),
    latestAvgScoreColumn: resolveColumn(['Latest Avg Score'], 'Latest Avg Score', true),
    latestDefectRateColumn: resolveColumn(
      ['Latest Defect Rate'],
      'Latest Defect Rate',
      true
    ),
    latestGsScoreColumn: resolveColumn(
      ['Latest GS Score', 'GS Score'],
      'Latest GS Score',
      false
    ),
    latestAttemptsColumn: resolveColumn(['Latest Attempts'], 'Latest Attempts', true),
    latestHoursWorkedColumn: resolveColumn(
      ['Latest Hours Worked'],
      'Latest Hours Worked',
      true
    ),
    weekColumns: weekColumns,
    lastDataColumn: Math.max.apply(null, nonInternalHeaderColumns),
  };
}

function columnLetter_(column) {
  let value = Number(column);
  if (!Number.isInteger(value) || value < 1) {
    throw new Error(`Invalid spreadsheet column number: ${column}`);
  }

  let letter = '';
  while (value > 0) {
    const remainder = (value - 1) % 26;
    letter = String.fromCharCode(65 + remainder) + letter;
    value = Math.floor((value - 1) / 26);
  }
  return letter;
}

function chooseContributorTemplateSource_(contributorSheets) {
  // If a tracker contains both layouts, use the newer GS Score layout for all
  // contributors added from this point forward. Existing tabs remain untouched.
  const gsScoreSheets = contributorSheets.filter((sheet) => {
    const schema = getContributorSchema_(sheet);
    return schema && schema.key === 'gs-score';
  });
  const candidates = gsScoreSheets.length > 0 ? gsScoreSheets : contributorSheets;
  return candidates[candidates.length - 1];
}

function ensureContributorTemplate_(ss, contributorSheets) {
  const source = chooseContributorTemplateSource_(contributorSheets);
  const sourceSchema = getContributorSchema_(source);
  let template = ss.getSheetByName(WORKADA_PATCH.templateSheet);

  if (template) {
    const templateSchema = getContributorSchema_(template);
    if (!templateSchema || templateSchema.key !== sourceSchema.key) {
      ss.deleteSheet(template);
      template = null;
    }
  }

  if (!template) {
    template = source.copyTo(ss).setName(WORKADA_PATCH.templateSheet);
  }

  clearContributorTemplateData_(template, sourceSchema);
  template.getRange('A1').setValue(WORKADA_PATCH.templateSheet);
  if (!template.isSheetHidden()) template.hideSheet();
  return template;
}

function clearContributorTemplateData_(template, schema) {
  template.getRange('E1:E2').clearContent();

  const calculatedHeaders = new Set([
    normalizeWorkadaHeader_('Productivity %'),
    normalizeWorkadaHeader_('Trend vs last week'),
  ]);

  schema.headers.forEach((header, index) => {
    if (!calculatedHeaders.has(normalizeWorkadaHeader_(header))) {
      template.getRange(5, index + 1, 25, 1).clearContent();
    }
  });
}

function ensureReportingStatusColumn_(log) {
  let column = findReportingStatusColumn_(log);

  if (!column) {
    // Place the helper after the last genuinely used column. This keeps the
    // original tracker on V, while a tracker with GS Score/Week 12 in V uses W.
    column = log.getLastColumn() + 1;
  }

  if (log.getMaxColumns() < column) {
    log.insertColumnsAfter(log.getMaxColumns(), column - log.getMaxColumns());
  }

  const headerCell = log.getRange(1, column);
  const header = String(headerCell.getDisplayValue()).trim();
  const lastRow = Math.max(log.getLastRow(), 2);

  if (!header) {
    log.getRange(1, Math.max(1, column - 1)).copyTo(
      headerCell,
      SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
      false
    );
    headerCell
      .setValue(WORKADA_PATCH.reportingStatusHeader)
      .setNote(
        'Internal status used by the Workada offboarding script. ' +
        'Do not edit this hidden column manually.'
      );

  }

  const contributorNames = log.getRange(2, 2, lastRow - 1, 1).getDisplayValues();
  const statuses = log.getRange(2, column, lastRow - 1, 1).getDisplayValues();
  const repairedStatuses = statuses.map((row, index) => {
    const status = String(row[0]).trim();
    const contributorName = String(contributorNames[index][0]).trim();

    if (
      status &&
      status !== WORKADA_PATCH.reportingActive &&
      status !== WORKADA_PATCH.reportingOffboarded
    ) {
      throw new Error(
        `Weekly Metrics Log ${columnLetter_(column)}${index + 2} contains an invalid ` +
        `internal reporting status: "${status}". No changes were made.`
      );
    }

    return [status || (contributorName ? WORKADA_PATCH.reportingActive : '')];
  });
  log.getRange(2, column, lastRow - 1, 1).setValues(repairedStatuses);

  if (!log.isColumnHiddenByUser(column)) log.hideColumns(column);
  return column;
}

function findReportingStatusColumn_(log) {
  const lastColumn = Math.max(log.getLastColumn(), 1);
  const headers = log.getRange(1, 1, 1, lastColumn).getDisplayValues()[0];
  const matches = [];

  headers.forEach((header, index) => {
    if (String(header).trim() === WORKADA_PATCH.reportingStatusHeader) {
      matches.push(index + 1);
    }
  });

  if (matches.length > 1) {
    throw new Error(
      `Weekly Metrics Log contains more than one ${WORKADA_PATCH.reportingStatusHeader} column. ` +
      'No changes were made.'
    );
  }
  return matches.length === 1 ? matches[0] : 0;
}

function getReportingStatusColumn_(log) {
  const column = findReportingStatusColumn_(log);
  if (!column) {
    throw new Error('The internal reporting status column is missing. Run Install / Repair Patch.');
  }
  return column;
}

function makeSummaryExpandable_(summary, roster, log, reportingStatusColumn) {
  const layout = getWeeklyMetricsLayout_(log);
  const statusColumn = reportingStatusColumn || getReportingStatusColumn_(log);
  const logRange = function(column) {
    const letter = columnLetter_(column);
    return `'${WORKADA_PATCH.logSheet}'!$${letter}$2:$${letter}`;
  };
  const boundedLogRange = function(column) {
    const letter = columnLetter_(column);
    return `'${WORKADA_PATCH.logSheet}'!$${letter}$2:$${letter}$${log.getMaxRows()}`;
  };
  const rosterRange = function(column) {
    const letter = columnLetter_(column);
    return `'${WORKADA_PATCH.rosterSheet}'!$${letter}$3:$${letter}$${roster.getMaxRows()}`;
  };
  const statusRange = logRange(statusColumn);
  const activeStatusLookup =
    `ARRAYFORMULA(IFNA(VLOOKUP(${rosterRange(2)},` +
    `{${boundedLogRange(layout.contributorColumn)},${boundedLogRange(statusColumn)}},` +
    `2,FALSE),"${WORKADA_PATCH.reportingOffboarded}"))`;
  const activeRosterCount = function(condition) {
    return `=SUMPRODUCT(N(${condition}),N(${activeStatusLookup}="${WORKADA_PATCH.reportingActive}"))`;
  };

  summary.getRange('A2').setValue(
    'Active-only reporting: pending Offboarding contributors remain included; finalized Offboarded contributors are excluded.'
  );
  summary.getRange('B5:B13').setFormulas([
    [`=COUNTIFS(${logRange(layout.weeksLoggedColumn)},">0",${statusRange},"${WORKADA_PATCH.reportingActive}")`],
    [`=COUNTIFS(${logRange(layout.latestTrendColumn)},"*up*",${statusRange},"${WORKADA_PATCH.reportingActive}")`],
    [`=COUNTIFS(${logRange(layout.latestTrendColumn)},"*down*",${statusRange},"${WORKADA_PATCH.reportingActive}")`],
    [`=COUNTIFS(${logRange(layout.latestTrendColumn)},"*flat*",${statusRange},"${WORKADA_PATCH.reportingActive}")`],
    [`=IFERROR(AVERAGEIFS(${logRange(layout.latestProductivityColumn)},${statusRange},"${WORKADA_PATCH.reportingActive}"),"")`],
    [`=IFERROR(AVERAGEIFS(${logRange(layout.latestDefectRateColumn)},${statusRange},"${WORKADA_PATCH.reportingActive}"),"")`],
    [`=IFERROR(AVERAGEIFS(${logRange(layout.latestAvgScoreColumn)},${statusRange},"${WORKADA_PATCH.reportingActive}"),"")`],
    [`=SUMIF(${statusRange},"${WORKADA_PATCH.reportingActive}",${logRange(layout.latestAttemptsColumn)})`],
    [`=SUMIF(${statusRange},"${WORKADA_PATCH.reportingActive}",${logRange(layout.latestHoursWorkedColumn)})`],
  ]);

  const activeContributorRow = summary.getRange('A14:B14');
  if (activeContributorRow.getDisplayValues()[0].every((value) => value === '')) {
    summary.getRange('A13:B13').copyTo(
      activeContributorRow,
      SpreadsheetApp.CopyPasteType.PASTE_FORMAT,
      false
    );
  }

  summary.getRange('A14').setValue('Active contributors');
  summary.getRange('B14').setFormula(
    `=COUNTIFS(${logRange(layout.contributorColumn)},"<>",${statusRange},"${WORKADA_PATCH.reportingActive}")`
  );
  summary.getRange('A15').setValue('Roster snapshot (active contributors only)');
  summary.getRange('A16:A19').setValues([
    ['In calibration'],
    ['In MM tasking'],
    ['At risk'],
    ['Inactive 7+ days'],
  ]);
  summary.getRange('B16:B19').setFormulas([
    [activeRosterCount(`${rosterRange(4)}="Calibration"`)],
    [activeRosterCount(`${rosterRange(4)}="MM Tasking"`)],
    [activeRosterCount(`${rosterRange(4)}="At Risk"`)],
    [activeRosterCount(`${rosterRange(8)}>=7`)],
  ]);
}

function updateStartHereInstructions_(ss) {
  const start = ss.getSheetByName(WORKADA_PATCH.startSheet);
  if (!start) return;

  const title = 'Safely offboarding contributors';
  const match = start.createTextFinder(title).matchEntireCell(true).findNext();
  const row = match ? match.getRow() : start.getLastRow() + 2;
  const instructions = [
    [title, ''],
    [
      '1. Begin offboarding',
      'Select one Pod Roster row, then choose Tracker → Begin Offboarding. Stage changes to Offboarding, but the contributor stays on the dashboard. To stop before finalizing, choose Tracker → Cancel Offboarding; the previous Stage is restored and the cancellation is logged.',
    ],
    [
      '2. Finalize offboarding',
      'When offboarding is complete, select the row and choose Tracker → Finalize Offboarding. Type OFFBOARD to remove the contributor from active reporting and hide their Pod Roster row, Weekly Metrics Log row, and contributor tab.',
    ],
    [
      '3. Review or restore',
      'Choose Tracker → Offboarded Records → Show Offboarded Contributors. Select the revealed Pod Roster row, choose Restore Selected Contributor, and type RESTORE. Restoring shows both rows and the contributor tab. Use Hide Offboarded Contributors when finished reviewing.',
    ],
    [
      'History is preserved',
      'The contributor tab, Pod Roster row, Weekly Metrics Log row, historical metrics, and audit history are hidden—not deleted.',
    ],
    [
      'Important safeguard',
      'Changing the Stage dropdown alone does not remove a contributor from reporting. Only Finalize Offboarding changes dashboard inclusion.',
    ],
  ];

  const target = start.getRange(row, 1, instructions.length, 2);
  target.setValues(instructions).setWrap(true).setVerticalAlignment('top');
  start.getRange(row, 1, 1, 2)
    .setBackground('#d9ead3')
    .setFontWeight('bold');
  start.getRange(row + 1, 1, instructions.length - 1, 1).setFontWeight('bold');
}

function extendTrackerConditionalFormatting_(roster, log) {
  const layout = getWeeklyMetricsLayout_(log);
  extendRules_(roster, [
    { startRow: 3, startColumn: 8, columns: 1 },
    { startRow: 3, startColumn: 10, columns: 1 },
  ]);

  extendRules_(log, [
    { startRow: 2, startColumn: layout.latestTrendColumn, columns: 1 },
    { startRow: 2, startColumn: layout.latestDefectRateColumn, columns: 1 },
    {
      startRow: 2,
      startColumn: layout.weekColumns[0].column,
      columns: layout.weekColumns.length,
    },
  ]);
}

function extendRules_(sheet, signatures) {
  const rules = sheet.getConditionalFormatRules();
  let changed = false;

  const updatedRules = rules.map((rule) => {
    const updatedRanges = rule.getRanges().map((range) => {
      const signature = signatures.find((item) =>
        range.getRow() === item.startRow &&
        range.getColumn() === item.startColumn &&
        range.getNumColumns() === item.columns
      );

      if (!signature || range.getLastRow() === sheet.getMaxRows()) return range;
      changed = true;
      return sheet.getRange(
        signature.startRow,
        signature.startColumn,
        sheet.getMaxRows() - signature.startRow + 1,
        signature.columns
      );
    });

    return rule.copy().setRanges(updatedRanges).build();
  });

  if (changed) sheet.setConditionalFormatRules(updatedRules);
}

function copyRowStructure_(sheet, sourceRow, target) {
  const source = sheet.getRange(sourceRow, 1, 1, target.getNumColumns());
  source.copyTo(target, SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  source.copyTo(target, SpreadsheetApp.CopyPasteType.PASTE_DATA_VALIDATION, false);
}

function writeRosterRow_(roster, row, quotedSheetName) {
  roster.getRange(row, 1, 1, 10).setValues([[
    '',
    `='${quotedSheetName}'!$A$1`,
    `=IF(B${row}="", "", LOWER(SUBSTITUTE(B${row}, " ", "")) & "@workada.co")`,
    '',
    '',
    '',
    `=IF('${quotedSheetName}'!$E$1="","",'${quotedSheetName}'!$E$1)`,
    `=IF(G${row}="","",TODAY()-G${row})`,
    `=IF('${quotedSheetName}'!$E$2="","",'${quotedSheetName}'!$E$2)`,
    '',
  ]]);
}

function writeMetricsRow_(log, row, contributorNumber, quotedSheetName, contributorSchema) {
  if (!contributorSchema) {
    throw new Error('The new contributor tab layout could not be verified. No changes were made.');
  }

  const layout = getWeeklyMetricsLayout_(log);
  const formulas = new Array(layout.lastDataColumn).fill('');
  const setColumn = function(column, value) {
    formulas[column - 1] = value;
  };
  const contributorColumn = function(header) {
    const normalizedHeader = normalizeWorkadaHeader_(header);
    const index = contributorSchema.headers.findIndex(
      (value) => normalizeWorkadaHeader_(value) === normalizedHeader
    );
    return index >= 0 ? index + 1 : 0;
  };
  const sourceRange = function(header) {
    const column = contributorColumn(header);
    if (!column) {
      throw new Error(
        `The contributor tab is missing the ${header} column required by Weekly Metrics Log.`
      );
    }
    const letter = columnLetter_(column);
    return `'${quotedSheetName}'!$${letter}$5:$${letter}$29`;
  };
  const latest = function(header) {
    return `=IFERROR(LOOKUP(9^99,${sourceRange(header)}),"")`;
  };

  const productivityRange = sourceRange('Productivity %');
  const latestProductivityLetter = columnLetter_(layout.latestProductivityColumn);

  setColumn(1, contributorNumber);
  setColumn(layout.contributorColumn, `=IFERROR('${quotedSheetName}'!$A$1,"")`);
  setColumn(layout.weeksLoggedColumn, `=COUNT(${productivityRange})`);
  setColumn(layout.latestProductivityColumn, `=IFERROR(LOOKUP(9^99,${productivityRange}),"")`);
  setColumn(
    layout.latestTrendColumn,
    `=ARRAY_CONSTRAIN(ARRAYFORMULA(IFERROR(IF(COUNT(${productivityRange})<2,"",` +
      `IF(${latestProductivityLetter}${row}>INDEX(${productivityRange},COUNT(${productivityRange})-1),` +
      `"▲ up",IF(${latestProductivityLetter}${row}<INDEX(${productivityRange},COUNT(${productivityRange})-1),` +
      `"▼ down","– flat"))),"")),1,1)`
  );
  setColumn(layout.latestAvgScoreColumn, latest('Avg Score'));
  setColumn(layout.latestDefectRateColumn, latest('Defect Rate'));
  setColumn(layout.latestAttemptsColumn, latest('Attempts'));
  setColumn(layout.latestHoursWorkedColumn, latest('Hours Worked'));

  if (layout.latestGsScoreColumn) {
    setColumn(layout.latestGsScoreColumn, latest('GS Score'));
  }

  layout.weekColumns.forEach((week) => {
    const sourceRow = 4 + week.number;
    const productivityColumn = columnLetter_(contributorColumn('Productivity %'));
    setColumn(
      week.column,
      `=IFERROR('${quotedSheetName}'!$${productivityColumn}$${sourceRow},"")`
    );
  });

  log.getRange(row, 1, 1, layout.lastDataColumn).setValues([formulas]);
}

function nextContributorNumber_(ss, startingNumber) {
  let number = startingNumber;
  while (ss.getSheetByName(`Contributor ${number}`)) number += 1;
  return number;
}

function quoteSheetName_(sheetName) {
  return sheetName.replace(/'/g, "''");
}

function assertBlankRow_(sheet, row, width, label) {
  const hasContent = sheet.getRange(row, 1, 1, width)
    .getDisplayValues()[0]
    .some((value) => value !== '');
  if (hasContent) {
    throw new Error(`${label} row ${row} is not blank. No changes were made.`);
  }
}