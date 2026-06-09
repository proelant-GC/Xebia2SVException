/**
 * Removes identity footprints from specialized security groups.
 * * @param {string} member Explicit email address identifier
 * @param {string} grp Target group target
 */
function removeMemberGrp(member, grp) { 
  try {  
    AdminDirectory.Members.remove(grp, member);
    logToSheet('SUCCESS', `Successfully unlinked user: ${member} from group entity: ${grp}`);
    return true;
  } catch (e) {
    logToSheet('ERROR', `Failed unlinking entity identifier: ${member} from ${grp}`, e.toString());
    return false;
  }
}

/**
 * Inserts identity footprints directly to designated security groups.
 * * @param {string} member Explicit email address identifier
 * @param {string} grp Target group target
 */
function addMemberGrp(member, grp) { 
  try {  
    AdminDirectory.Members.insert({ email: member, role: "MEMBER" }, grp);
    logToSheet('SUCCESS', `Successfully assigned user: ${member} into group entity: ${grp}`);
    return true;
  } catch (e) {
    logToSheet('ERROR', `Failed assigning entity identifier: ${member} into ${grp}`, e.toString());
    return false;
  }
}

/**
 * Returns clean lowercase structural matrices containing remote profiles currently assigned inside target group.
 * * @param {string} groupKey Core group email reference
 * @returns {Array<string>} Group membership array matrices
 */
function getLocalGrpMembers(groupKey) {
  const rows = [];
  let pageToken;
  let page;
  
  try {
    do {
      page = AdminDirectory.Members.list(groupKey, {
        customer: CUST_ID,
        roles: "OWNER, MANAGER, MEMBER",
        maxResults: 500,
        pageToken: pageToken,
      });
      
      const members = page.members;
      if (members && members.length > 0) {
        for (let i = 0; i < members.length; i++) {
          rows.push(members[i].email.toLowerCase());
        }
      }
      pageToken = page.nextPageToken;
    } while (pageToken);
    
    return rows;
  } catch (e) {
    logToSheet('ERROR', `Failed retrieving secure group directory entries from ${groupKey}`, e.toString());
    throw e; // Interruption safeguards against destructive cascade sweeps
  }
}

/**
 * Initiates a Google Drive & Docs data transfer request using Workspace REST API.
 * * @param {string} sourceEmail Target account to move files from
 * @param {string} targetEmail Target account to move files to
 * @returns {boolean} Whether transfer request was created successfully
 */
function transferDriveData(sourceEmail, targetEmail) {
  try {
    const sourceUser = AdminDirectory.Users.get(sourceEmail);
    const targetUser = AdminDirectory.Users.get(targetEmail);
    const sourceId = sourceUser.id;
    const targetId = targetUser.id;

    const url = "https://admin.googleapis.com/admin/datatransfer/v1/transfers";
    const payload = {
      "oldOwnerUserId": sourceId,
      "newOwnerUserId": targetId,
      "applicationDataTransfers": [
        {
          "applicationId": "55656082996", // Drive & Docs ID
          "applicationTransferParams": [
            {
              "key": "PRIVACY_LEVEL",
              "value": ["PRIVATE", "SHARED"]
            }
          ]
        }
      ]
    };

    const options = {
      "method": "POST",
      "headers": {
        "Authorization": "Bearer " + ScriptApp.getOAuthToken(),
      },
      "contentType": "application/json",
      "payload": JSON.stringify(payload),
      "muteHttpExceptions": true
    };

    const response = UrlFetchApp.fetch(url, options);
    const responseCode = response.getResponseCode();
    const responseText = response.getContentText();

    if (responseCode === 200 || responseCode === 201) {
      logToSheet('SUCCESS', `Successfully initiated Drive transfer from ${sourceEmail} to ${targetEmail}`);
      return true;
    } else {
      logToSheet('ERROR', `Drive transfer initiation failed from ${sourceEmail} to ${targetEmail}`, responseText);
      return false;
    }
  } catch (e) {
    logToSheet('ERROR', `Failed executing Drive transfer from ${sourceEmail} to ${targetEmail}`, e.toString());
    return false;
  }
}

/**
 * Checks the status of the latest Drive data transfer request for a given source user.
 * * @param {string} sourceId The Workspace numeric identifier of the old owner user
 * @returns {string|null} status string ("completed", "inProgress", "failed") or null if none
 */
function getTransferStatus(sourceId) {
  try {
    const url = `https://admin.googleapis.com/admin/datatransfer/v1/transfers?oldOwnerUserId=${sourceId}`;
    const options = {
      "method": "GET",
      "headers": {
        "Authorization": "Bearer " + ScriptApp.getOAuthToken(),
      },
      "muteHttpExceptions": true
    };
    
    const response = UrlFetchApp.fetch(url, options);
    const responseCode = response.getResponseCode();
    if (responseCode === 200) {
      const data = JSON.parse(response.getContentText());
      const transfers = data.dataTransfers;
      if (transfers && transfers.length > 0) {
        // Filter transfers specifically involving the Drive and Docs Application ID
        const driveTransfers = transfers.filter(function(t) {
          return t.applicationDataTransfers && t.applicationDataTransfers.some(function(a) {
            return a.applicationId === "55656082996";
          });
        });
        if (driveTransfers.length > 0) {
          return driveTransfers[0].status; // Returns most recent chronological status
        }
      }
    }
  } catch (e) {
    logToSheet('ERROR', `Failed checking transfer status for ID ${sourceId}`, e.toString());
  }
  return null;
}