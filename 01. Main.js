/**
 * Queries target Directory Organizational Units and updates the Master Workspace inventory sheet.
 * Enhanced to extract suspension status, reasons, and calculated inactivity windows.
 */
function listAccounts() {
  const startTime = new Date().getTime();
  logToSheet('INFO', `Starting retrieval of directory accounts under ${ORG_PATH}`);
  
  let pageToken;
  let page;
  const returnArray = [["eMail", "Name", "Creation Time", "Last Login", "Days Since Last Login", "Suspended", "Suspension Reason", "Processed"]];
  const query = `orgUnitPath='${ORG_PATH}'`;
  
  try {
    do {
      page = AdminDirectory.Users.list({
        customer: CUST_ID,
        orderBy: 'givenName',
        query: query,
        maxResults: 100,
        pageToken: pageToken
      });
      
      const users = page.users;
      if (users && users.length > 0) {
        for (let i = 0; i < users.length; i++) {
          const user = users[i];
          
          // Calculate elapsed days since the user's last login
          const lastLoginStr = user.lastLoginTime;
          let daysSinceLastLogin = 'Never';
          if (lastLoginStr && !lastLoginStr.startsWith('1970-01-01')) {
            const lastLoginDate = new Date(lastLoginStr);
            const currentDate = new Date();
            const timeDiff = currentDate.getTime() - lastLoginDate.getTime();
            daysSinceLastLogin = Math.max(0, Math.floor(timeDiff / (1000 * 60 * 60 * 24)));
          }

          returnArray.push([
            user.primaryEmail.toLowerCase(),
            user.name.fullName,
            user.creationTime,
            (lastLoginStr && !lastLoginStr.startsWith('1970-01-01')) ? lastLoginStr : 'Never',
            daysSinceLastLogin,
            user.suspended ? 'Yes' : 'No',
            user.suspensionReason || '',
            ''
          ]);
        }
      }
      pageToken = page.nextPageToken;
    } while (pageToken);
    
    const userSheet = SpreadsheetApp.openById(MASTER_SHEET_ID).getSheetByName("Accounts");
    if (!userSheet) {
      logToSheet('ERROR', 'Processing halted: Target database sheet "Accounts" does not exist.');
      return;
    }
    
    userSheet.clear();
    userSheet.getRange(1, 1, returnArray.length, returnArray[0].length).setValues(returnArray);
    
    const duration = ((new Date().getTime() - startTime) / 1000).toFixed(2);
    logToSheet('INFO', `Successfully refreshed ${returnArray.length - 1} records on database sheet in ${duration}s`);
  } catch (e) {
    logToSheet('ERROR', `Failed parsing directory components for ${ORG_PATH}`, e.toString());
  }
}

/**
 * Reconciles the local Workspace target index with active remote Google Group memberships.
 * Automatically saves checkpoint status before hitting enterprise limits.
 */
function processAccounts() {
  const startTime = new Date().getTime();
  const props = PropertiesService.getScriptProperties();
  
  let state = {
    inProgress: props.getProperty('STATE_IN_PROGRESS') === 'true',
    newMembers: [],
    removedMembers: [],
    indexAdd: 0,
    indexRemove: 0
  };
  
  try {
    if (state.inProgress) {
      logToSheet('INFO', 'Resuming reconciliation batch execution sequence from saved checkpoint.');
      state.newMembers = JSON.parse(props.getProperty('STATE_NEW_MEMBERS') || '[]');
      state.removedMembers = JSON.parse(props.getProperty('STATE_REMOVED_MEMBERS') || '[]');
      state.indexAdd = parseInt(props.getProperty('STATE_INDEX_ADD') || '0', 10);
      state.indexRemove = parseInt(props.getProperty('STATE_INDEX_REMOVE') || '0', 10);
    } else {
      logToSheet('INFO', 'Evaluating modifications for security groups.');
      
      const ss = SpreadsheetApp.openById(MASTER_SHEET_ID);
      const userSheet = ss.getSheetByName("Accounts");
      if (!userSheet) {
        logToSheet('ERROR', 'Aborting reconciliation operation: "Accounts" source data missing.');
        return;
      }
      
      const userData = userSheet.getDataRange().getValues();
      userData.shift(); // Remove headers
      
      const exceptionSheet = ss.getSheetByName("Exceptions");
      let exceptions = [];
      if (exceptionSheet) {
        const exceptionData = exceptionSheet.getDataRange().getValues();
        exceptionData.shift(); // Remove headers
        exceptions = getCol(exceptionData, 0); // Manual exclusion overrides
      }
      
      const targetUsers = getCol(userData, 0);
      const exceptionSet = new Set(exceptions);
      
      // Separate active automation cohorts from explicit exclusions
      const syncTargetUsers = targetUsers.filter(email => !exceptionSet.has(email));
      const syncTargetSet = new Set(syncTargetUsers);
      
      const currentGroupMembers = getLocalGrpMembers(EX_GROUP);
      const currentGroupSet = new Set(currentGroupMembers);
      
      // Calculate delta metrics natively using sets
      state.newMembers = syncTargetUsers.filter(email => !currentGroupSet.has(email));
      state.removedMembers = currentGroupMembers.filter(email => !syncTargetSet.has(email) && !exceptionSet.has(email));
      
      state.indexAdd = 0;
      state.indexRemove = 0;
      state.inProgress = true;
      
      props.setProperties({
        'STATE_IN_PROGRESS': 'true',
        'STATE_NEW_MEMBERS': JSON.stringify(state.newMembers),
        'STATE_REMOVED_MEMBERS': JSON.stringify(state.removedMembers),
        'STATE_INDEX_ADD': '0',
        'STATE_INDEX_REMOVE': '0'
      });
      
      logToSheet('INFO', `Analysis verified: ${state.newMembers.length} staging insertions, ${state.removedMembers.length} staging removals.`);
    }
    
    // Execute scheduled insertions loops
    while (state.indexAdd < state.newMembers.length) {
      if ((new Date().getTime() - startTime) > MAX_RUNTIME_MS) {
        saveSyncState(props, state);
        scheduleResumeTrigger();
        logToSheet('WARNING', `Approaching runtime limit boundary. Paused addition index at: ${state.indexAdd}/${state.newMembers.length}`);
        return;
      }
      const member = state.newMembers[state.indexAdd];
      addMemberGrp(member, EX_GROUP);
      state.indexAdd++;
    }
    
    // Execute scheduled removals loops
    while (state.indexRemove < state.removedMembers.length) {
      if ((new Date().getTime() - startTime) > MAX_RUNTIME_MS) {
        saveSyncState(props, state);
        scheduleResumeTrigger();
        logToSheet('WARNING', `Approaching runtime limit boundary. Paused removal index at: ${state.indexRemove}/${state.removedMembers.length}`);
        return;
      }
      const member = state.removedMembers[state.indexRemove];
      removeMemberGrp(member, EX_GROUP);
      state.indexRemove++;
    }
    
    // Clear persistence footprints upon seamless operation completions
    clearSyncState(props);
    logToSheet('INFO', `Directory baseline realignment completely processed for: ${EX_GROUP}`);
  } catch (e) {
    logToSheet('ERROR', 'Fatal interruption during execution of processAccounts Engine', e.toString());
  }
}

/**
 * Sweeps directory structural systems roots, migrating users to specified organizational sub-units.
 * Schema aligned with the updated listAccounts output headers.
 */
function moveAccountsfromRoot() {
  logToSheet('INFO', `Beginning organizational relocation parameters from base domain level [${ROOT}]`);
  
  let pageToken;
  let page;
  const returnArray = [["eMail", "Name", "Creation Time", "Last Login", "Days Since Last Login", "Suspended", "Suspension Reason", "Processed"]];
  const query = `orgUnitPath='${ROOT}'`;
  
  try {
    do {
      page = AdminDirectory.Users.list({
        customer: CUST_ID,
        orderBy: 'givenName',
        query: query,
        maxResults: 100,
        pageToken: pageToken
      });
      
      const users = page.users;
      if (users) {
        for (let i = 0; i < users.length; i++) {
          const user = users[i];
          if (user.orgUnitPath === ROOT) {
            // Calculate elapsed days since the user's last login
            const lastLoginStr = user.lastLoginTime;
            let daysSinceLastLogin = 'Never';
            if (lastLoginStr && !lastLoginStr.startsWith('1970-01-01')) {
              const lastLoginDate = new Date(lastLoginStr);
              const currentDate = new Date();
              const timeDiff = currentDate.getTime() - lastLoginDate.getTime();
              daysSinceLastLogin = Math.max(0, Math.floor(timeDiff / (1000 * 60 * 60 * 24)));
            }

            returnArray.push([
              user.primaryEmail.toLowerCase(),
              user.name.fullName,
              user.creationTime,
              (lastLoginStr && !lastLoginStr.startsWith('1970-01-01')) ? lastLoginStr : 'Never',
              daysSinceLastLogin,
              user.suspended ? 'Yes' : 'No',
              user.suspensionReason || '',
              ''
            ]);
          }
        }
      }
      pageToken = page.nextPageToken;
    } while (pageToken);
    
    const rootSheet = SpreadsheetApp.openById(MASTER_SHEET_ID).getSheetByName("Root");
    if (!rootSheet) {
      logToSheet('ERROR', 'Migration terminated: Tracking sheet destination "Root" does not exist.');
      return;
    }
    
    rootSheet.clear();
    rootSheet.getRange(1, 1, returnArray.length, returnArray[0].length).setValues(returnArray);
    logToSheet('INFO', `Discovered ${returnArray.length - 1} unmanaged profiles on root level. Launching explicit adjustments.`);
    
    let processedCount = 0;
    for (let j = 1; j < returnArray.length; j++) {
      const userKey = returnArray[j][0];
      try {
        const userObj = AdminDirectory.Users.get(userKey);
        userObj.orgUnitPath = TRANSFER_ORG;
        AdminDirectory.Users.update(userObj, userKey);
        processedCount++;
        logToSheet('INFO', `Successfully migrated ${userKey} to targeted path: ${TRANSFER_ORG}`);
      } catch (err) {
        logToSheet('ERROR', `Migration error processing account identifier: ${userKey}`, err.toString());
      }
    }
    logToSheet('INFO', `Relocation operations closed out. Managed total updates: ${processedCount}/${returnArray.length - 1}`);
  } catch (e) {
    logToSheet('ERROR', 'System-wide failure processing root level sweeps', e.toString());
  }
}

/**
 * Weekly Sunday cleanup utility that removes suspended accounts.
 * Safely transfers all Google Drive data to the designated OFFBOARDING_ACCOUNT beforehand.
 * Modified to only delete users suspended and inactive for more than DAYS_TILL_REMOVE days.
 * Includes a Dry Run mode and sends a styled HTML audit email.
 */
function cleanupSuspendedAccounts() {
  const startTime = new Date().getTime();
  const isDryRun = (typeof CLEANUP_DRY_RUN !== 'undefined') ? CLEANUP_DRY_RUN : true;
  const daysTillRemove = (typeof DAYS_TILL_REMOVE !== 'undefined') ? DAYS_TILL_REMOVE : 90;
  
  logToSheet('INFO', `Starting suspended offboarding cleanup cycle for OU ${ORG_PATH}. Mode: ${isDryRun ? 'DRY RUN' : 'LIVE RUN'}. Threshold: ${daysTillRemove} days.`);

  let pageToken;
  let page;
  let allSuspendedUsers = [];
  const reportData = []; // Buffer to compile processed user statuses for the HTML report

  try {
    // 1. Collect all suspended accounts within the target OU
    const query = `orgUnitPath='${ORG_PATH}' isSuspended=true`;
    do {
      page = AdminDirectory.Users.list({
        customer: CUST_ID,
        query: query,
        maxResults: 100,
        pageToken: pageToken
      });

      const users = page.users;
      if (users && users.length > 0) {
        allSuspendedUsers = allSuspendedUsers.concat(users);
      }
      pageToken = page.nextPageToken;
    } while (pageToken);

    logToSheet('INFO', `Found ${allSuspendedUsers.length} total suspended accounts under ${ORG_PATH}`);

    if (allSuspendedUsers.length === 0) {
      logToSheet('INFO', 'No suspended user entities found to evaluate.');
      return;
    }

    // 2. Validate Offboarding destination exists (unless Dry Run is enabled)
    if (!isDryRun) {
      try {
        AdminDirectory.Users.get(OFFBOARDING_ACCOUNT);
      } catch (err) {
        logToSheet('ERROR', `Cleanup aborted: OFFBOARDING_ACCOUNT [${OFFBOARDING_ACCOUNT}] is invalid or does not exist.`, err.toString());
        return;
      }
    }

    // 3. Process each suspended user based on inactivity calculations
    for (let i = 0; i < allSuspendedUsers.length; i++) {
      const user = allSuspendedUsers[i];
      const email = user.primaryEmail.toLowerCase();
      const userId = user.id;

      if (email === OFFBOARDING_ACCOUNT.toLowerCase()) {
        continue; // Protect the destination account from self-deletion
      }

      // Calculate elapsed days since last login
      const lastLoginStr = user.lastLoginTime;
      let daysSinceLastLogin = 999999; // Default to indefinitely inactive if never logged in
      if (lastLoginStr && !lastLoginStr.startsWith('1970-01-01')) {
        const lastLoginDate = new Date(lastLoginStr);
        const currentDate = new Date();
        const timeDiff = currentDate.getTime() - lastLoginDate.getTime();
        daysSinceLastLogin = Math.max(0, Math.floor(timeDiff / (1000 * 60 * 60 * 24)));
      }

      // Filter against inactivity parameter
      if (daysSinceLastLogin < daysTillRemove) {
        logToSheet('INFO', `Skipping suspended user ${email} (Inactive for ${daysSinceLastLogin} days, threshold is ${daysTillRemove})`);
        continue; 
      }

      let statusText = "";
      let detailText = "";

      // Query active transfer status pipelines
      const status = getTransferStatus(userId);

      if (status === null) {
        // No pipeline found: Initiate drive transfer
        if (isDryRun) {
          statusText = "Dry Run: Transfer Simulated";
          detailText = `Would initiate Google Drive data transfer to archive: ${OFFBOARDING_ACCOUNT}`;
          logToSheet('INFO', `[DRY RUN] Would initiate Drive transfer for ${email}`);
        } else {
          const initiated = transferDriveData(email, OFFBOARDING_ACCOUNT);
          if (initiated) {
            statusText = "Transfer Initiated";
            detailText = `Initiated Drive data transfer to ${OFFBOARDING_ACCOUNT}. Deletion deferred.`;
          } else {
            statusText = "Transfer Failed";
            detailText = "Failed to establish Drive transfer pipeline.";
          }
        }
      } else if (status.toLowerCase() === 'inprogress' || status.toLowerCase() === 'requested') {
        // Pipeline actively processing
        statusText = "Transfer In Progress";
        detailText = `Drive transfer status: ${status.toUpperCase()}. Account deletion deferred.`;
        logToSheet('INFO', `Drive transfer for ${email} is ${status.toUpperCase()}. Deletion deferred.`);
      } else if (status.toLowerCase() === 'completed') {
        // Pipeline complete: Safe to remove account
        if (isDryRun) {
          statusText = "Dry Run: Deletion Simulated";
          detailText = "Drive transfer is COMPLETED. Would remove user directory profile.";
          logToSheet('INFO', `[DRY RUN] Would delete user ${email} (Drive transfer completed)`);
        } else {
          try {
            AdminDirectory.Users.remove(email);
            statusText = "Account Deleted";
            detailText = "Drive transfer completed successfully. User directory account removed.";
            logToSheet('SUCCESS', `Deleted suspended user account: ${email}`);
          } catch (delError) {
            statusText = "Deletion Failed";
            detailText = `Error during user removal: ${delError.toString()}`;
            logToSheet('ERROR', `Failed deleting account: ${email}`, delError.toString());
          }
        }
      } else if (status.toLowerCase() === 'failed') {
        // Pipeline failed: Safeguard data and alert
        statusText = "Transfer Failed";
        detailText = "Drive transfer status is FAILED. Deletion deferred for security and data loss protection.";
        logToSheet('ERROR', `Drive data transfer is FAILED for ${email}. Deletion deferred.`);
      }

      reportData.push({
        email: email,
        name: user.name.fullName,
        lastLogin: (lastLoginStr && !lastLoginStr.startsWith('1970-01-01')) ? lastLoginStr : 'Never',
        daysInactive: daysSinceLastLogin === 999999 ? 'Never Logged In' : daysSinceLastLogin,
        status: statusText,
        details: detailText
      });
    }

    // 4. Send the HTML Audit report to the archive destination
    if (reportData.length > 0) {
      sendHtmlReport(reportData, isDryRun, daysTillRemove);
    } else {
      logToSheet('INFO', "No suspended accounts matched the criteria. Reporting skipped.");
    }

    const duration = ((new Date().getTime() - startTime) / 1000).toFixed(2);
    logToSheet('INFO', `Suspended account cleanup finished in ${duration}s`);
  } catch (e) {
    logToSheet('ERROR', 'Fatal exception in cleanupSuspendedAccounts execution', e.toString());
  }
}

/**
 * Generates and delivers a styled HTML report auditing the cleanup results.
 * * @param {Array<Object>} reportData Collection of processed user account metrics
 * @param {boolean} isDryRun Dry run parameter configuration
 * @param {number} daysTillRemove Parameter threshold
 */
function sendHtmlReport(reportData, isDryRun, daysTillRemove) {
  const subject = `🛡️ [2SV Sync Admin] Suspended Accounts Cleanup Report ${isDryRun ? '(DRY RUN)' : '(LIVE ACTION)'}`;
  
  let htmlBody = `
  <!DOCTYPE html>
  <html>
  <head>
    <meta charset="utf-8">
    <style>
      body { font-family: -apple-system, BlinkMacSystemFont, "Segoe UI", Roboto, Arial, sans-serif; color: #334155; line-height: 1.5; margin: 0; padding: 20px; background-color: #f8fafc; }
      .container { max-width: 850px; margin: 0 auto; background: #ffffff; padding: 32px; border-radius: 12px; box-shadow: 0 4px 6px -1px rgba(0, 0, 0, 0.05), 0 2px 4px -2px rgba(0, 0, 0, 0.05); border: 1px solid #e2e8f0; }
      .header { border-bottom: 2px solid #f1f5f9; padding-bottom: 20px; margin-bottom: 24px; }
      .title { font-size: 22px; font-weight: 700; color: #0f172a; margin: 0; }
      .badge { display: inline-block; padding: 4px 12px; border-radius: 9999px; font-size: 11px; font-weight: 700; letter-spacing: 0.05em; text-transform: uppercase; margin-top: 8px; }
      .badge-dry { background-color: #fef3c7; color: #92400e; border: 1px solid #fde68a; }
      .badge-live { background-color: #fee2e2; color: #991b1b; border: 1px solid #fca5a5; }
      .meta-box { background-color: #f8fafc; padding: 20px; border-radius: 8px; margin-bottom: 24px; border: 1px solid #e2e8f0; }
      .meta-title { font-size: 13px; font-weight: 700; color: #475569; text-transform: uppercase; letter-spacing: 0.05em; margin: 0 0 12px 0; }
      .meta-grid { display: grid; grid-template-columns: 1fr 1fr; gap: 12px; font-size: 13px; }
      .meta-label { color: #64748b; font-weight: 500; }
      .meta-value { color: #0f172a; font-weight: 600; }
      table { width: 100%; border-collapse: collapse; margin-top: 16px; font-size: 13px; border: 1px solid #f1f5f9; }
      th { background-color: #f8fafc; color: #475569; font-weight: 600; text-align: left; padding: 12px 16px; border-bottom: 2px solid #e2e8f0; }
      td { padding: 14px 16px; border-bottom: 1px solid #f1f5f9; color: #334155; }
      tr:hover { background-color: #f8fafc; }
      .status-badge { display: inline-block; padding: 4px 8px; border-radius: 4px; font-size: 10px; font-weight: 700; text-transform: uppercase; }
      .status-deleted { background-color: #dcfce7; color: #166534; }
      .status-initiated { background-color: #dbeafe; color: #1e40af; }
      .status-inprogress { background-color: #fef3c7; color: #92400e; }
      .status-failed { background-color: #fee2e2; color: #991b1b; }
      .status-dry { background-color: #f1f5f9; color: #475569; border: 1px solid #cbd5e1; }
      .footer { margin-top: 32px; font-size: 12px; color: #94a3b8; text-align: center; border-top: 1px solid #f1f5f9; padding-top: 16px; }
    </style>
  </head>
  <body>
    <div class="container">
      <div class="header">
        <h1 class="title">🧹 Suspended Accounts Cleanup Report</h1>
        <span class="badge ${isDryRun ? 'badge-dry' : 'badge-live'}">
          ${isDryRun ? 'Dry Run Mode (Simulated Operations)' : 'Live Action Mode (Changes Applied)'}
        </span>
      </div>
      
      <div class="meta-box">
        <h3 class="meta-title">Execution Environment Parameters</h3>
        <div class="meta-grid">
          <div>
            <span class="meta-label">Organizational Scope (OU):</span>
            <span class="meta-value">${ORG_PATH}</span>
          </div>
          <div>
            <span class="meta-label">Required Inactivity Window:</span>
            <span class="meta-value">${daysTillRemove} Days</span>
          </div>
          <div>
            <span class="meta-label">Archive Target Account:</span>
            <span class="meta-value">${OFFBOARDING_ACCOUNT}</span>
          </div>
          <div>
            <span class="meta-label">Execution Time (CET):</span>
            <span class="meta-value">${new Date().toLocaleString('nl-NL', { timeZone: 'Europe/Brussels' })}</span>
          </div>
        </div>
      </div>

      <h3 style="color:#0f172a; font-size:16px; font-weight:700; margin-bottom:12px;">Processed Accounts (${reportData.length})</h3>
      <table>
        <thead>
          <tr>
            <th>User Account</th>
            <th>Days Inactive</th>
            <th>Operation Status</th>
            <th>Details</th>
          </tr>
        </thead>
        <tbody>
  `;

  reportData.forEach(row => {
    let statusClass = "status-dry";
    if (row.status === "Account Deleted") statusClass = "status-deleted";
    else if (row.status === "Transfer Initiated") statusClass = "status-initiated";
    else if (row.status === "Transfer In Progress") statusClass = "status-inprogress";
    else if (row.status.includes("Failed")) statusClass = "status-failed";

    htmlBody += `
      <tr>
        <td>
          <strong style="color:#0f172a; font-size:13px;">${row.name}</strong><br>
          <span style="color:#64748b; font-size:11px;">${row.email}</span>
        </td>
        <td style="font-weight: 500;">${row.daysInactive}</td>
        <td><span class="status-badge ${statusClass}">${row.status}</span></td>
        <td style="color:#475569; font-size:12px;">${row.details}</td>
      </tr>
    `;
  });

  htmlBody += `
        </tbody>
      </table>

      <div class="footer">
        This is an automated system auditing email dispatch from your Apps Script instance.<br>
        Identity Workspace Admin Spreadsheet ID: <code>${MASTER_SHEET_ID}</code>
      </div>
    </div>
  </body>
  </html>
  `;

  let recipient = OFFBOARDING_ACCOUNT;
  let ccRecipient = "";
  try {
    ccRecipient = Session.getActiveUser().getEmail();
  } catch (e) {
    // CC recipient fallback if execution runs via non-interactive background triggers
  }

  const mailOptions = {
    to: recipient,
    subject: subject,
    htmlBody: htmlBody
  };

  if (ccRecipient && ccRecipient.toLowerCase() !== recipient.toLowerCase()) {
    mailOptions.cc = ccRecipient;
  }

  MailApp.sendEmail(mailOptions);
  logToSheet('INFO', `Cleanup report successfully sent to: ${recipient} ${ccRecipient ? '(CC: ' + ccRecipient + ')' : ''}`);
}

function saveSyncState(props, state) {
  props.setProperties({
    'STATE_INDEX_ADD': state.indexAdd.toString(),
    'STATE_INDEX_REMOVE': state.indexRemove.toString()
  });
}

function clearSyncState(props) {
  props.deleteProperty('STATE_IN_PROGRESS');
  props.deleteProperty('STATE_NEW_MEMBERS');
  props.deleteProperty('STATE_REMOVED_MEMBERS');
  props.deleteProperty('STATE_INDEX_ADD');
  props.deleteProperty('STATE_INDEX_REMOVE');
}

/**
 * Reset endpoint handles clearing stale metadata blocks manually via custom sheets controls.
 */
function forceResetSyncState() {
  clearSyncState(PropertiesService.getScriptProperties());
  const triggers = ScriptApp.getProjectTriggers();
  for (let trigger of triggers) {
    if (trigger.getHandlerFunction() === 'resumeProcessAccounts') {
      ScriptApp.deleteTrigger(trigger);
    }
  }
  logToSheet('INFO', 'Properties values and dynamic scheduling flags manually flushed.');
}