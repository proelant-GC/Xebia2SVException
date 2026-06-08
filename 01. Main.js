function listAccounts()
{
  var pageToken, page;
  var returnArray = new Array();
  console.log('Start retrieving shared MBXs from '+ORG_PATH);
  returnArray.push(["eMail","Name","Creation Time","Last Login","Processed"]);
  var query = "orgUnitPath='"+ORG_PATH+"'";
  do 
  {
    page = AdminDirectory.Users.list({
      customer: CUST_ID,
      orderBy: 'givenName',
      query: query,
      maxResults: 100,
      pageToken: pageToken
    });
    var users = page.users;
    if (users) 
    {
      for (var i = 0; i < users.length; i++) 
      {
        var user = users[i];
        returnArray.push([user.primaryEmail.toLocaleLowerCase(),user.name.fullName,user.creationTime,user.lastLoginTime,'']);
      }
    } else {
      console.log('No users found.');
    }
    pageToken = page.nextPageToken;
  } while (pageToken);
  var userSheet = SpreadsheetApp.openById(MASTER_SHEET_ID).getSheetByName("Accounts");
  userSheet.clear();
  userSheet.getRange(1, 1, returnArray.length, returnArray[0].length).setValues(returnArray);
  console.log('End retrieving shared MBXs from '+ORG_PATH);
}

function processAccounts()
{
  var localMembers, users, userSheet, userData, removedMembers, newMembers, exceptionData, exceptions;
  userSheet = SpreadsheetApp.openById(MASTER_SHEET_ID).getSheetByName("Accounts");
  userData = userSheet.getDataRange().getValues();
  // remove header row 
  userData.shift();
  exceptionData = SpreadsheetApp.openById(MASTER_SHEET_ID).getSheetByName("Exceptions").getDataRange().getValues();
  // remove header row 
  exceptionData.shift();
  users = getCol(userData, 0);
  exceptions = getCol(exceptionData, 0);
  localMembers = getLocalGrpMembers(EX_GROUP);
  removedMembers = localMembers.diff(users);   
  newMembers = users.diff(localMembers);  
  if (newMembers.length > 0)
  {
    newMembersSTR = "";
    console.log('Start adding new users to '+EX_GROUP);
    for (var i=0;i<newMembers.length;i++)
    {
      addMemberGrp(newMembers[i],EX_GROUP);
    }
    console.log('Finished adding new users to '+EX_GROUP); 
  }  
  if (removedMembers.length >0)
  {
    console.log('Start removing obsolete users from '+EX_GROUP);
    removedMembersSTR = "";
    for (var j=0;j<removedMembers.length;j++)
    {
      if (localMembers.indexOf(removedMembers[j]) > -1)
      {
        removeMemberGrp(removedMembers[j],EX_GROUP);
        removedMembersSTR = removedMembersSTR + "<li>"+removedMembers[j]+"</li>";
      }  
    }
    console.log('Finished removing obsolete users from '+EX_GROUP);
  }
  console.log('Finished updating '+EX_GROUP);

  var debug=true;
}

function moveAccountsfromRoot()
{
  var pageToken, page;
  var returnArray = new Array();
  console.log('Start retrieving shared MBXs from '+ROOT);
  returnArray.push(["eMail","Name","Creation Time","Last Login","Processed"]);
  var query = "orgUnitPath='"+ROOT+"'";
  var user, userKey;
  do 
  {
    page = AdminDirectory.Users.list({
      customer: CUST_ID,
      orderBy: 'givenName',
      query: query,
      maxResults: 100,
      pageToken: pageToken
    });
    var users = page.users;
    if (users) 
    {
      for (var i = 0; i < users.length; i++) 
      {
        user = users[i];
        if (user.orgUnitPath == ROOT)
        {
          returnArray.push([user.primaryEmail.toLocaleLowerCase(),user.name.fullName,user.creationTime,user.lastLoginTime,'']);
        }  
      }
    } else {
      console.log('No users found.');
    }
    pageToken = page.nextPageToken;
  } while (pageToken);
  var userSheet = SpreadsheetApp.openById(MASTER_SHEET_ID).getSheetByName("Root");
  userSheet.clear();
  userSheet.getRange(1, 1, returnArray.length, returnArray[0].length).setValues(returnArray);
  console.log('End retrieving shared MBXs from '+ROOT);
  //Move the users to the transfer org
  for (var j=1; j<returnArray.length;j++)
  {
    userKey = returnArray[j][0];
    user = AdminDirectory.Users.get(userKey);
    user.orgUnitPath=TRANSFER_ORG;
    AdminDirectory.Users.update(user,user.primaryEmail);
    console.log('Moved user '+user.primaryEmail);
  }
}


