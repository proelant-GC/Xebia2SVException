function removeMemberGrp(member,grp)
{ 
  console.log ("trying to remove "+member+" from group "+grp);
  var result = "";
  try 
  {  
    result = AdminDirectory.Members.remove(grp,member);
  } catch (e) {
    result = "remove of "+member+" from group "+grp+" failed, message was "+e.message;  
    console.log(result)
  }
  console.log(result);
  return result;
}

function addMemberGrp(member,grp)
{ 
  var result = "";
  console.log ("trying to add "+member+" from group "+grp);
  try 
  {  
    result = AdminDirectory.Members.insert({email: member,role:"MEMBER"},grp);
  } catch (e) {
    result = "adding failed, message was "+e.message;  
  }  
  console.log(result);
  return result;
}

function getLocalGrpMembers(groupKey)
{
  var rows = [];
  var pageToken, page;
  do 
  {
    page = AdminDirectory.Members.list(groupKey,
           {
            customer: CUST_ID,
            roles : "OWNER, MANAGER, MEMBER",
            maxResults: 500,
            pageToken: pageToken,
           });
    var members = page.members
    if (members)
    {
      for (var i = 0; i < members.length; i++)
      {
        var member = members[i];
        //var row = [groupKey, member.email, member.role, member.status];
        rows.push(member.email);
      }
    }
    pageToken = page.nextPageToken;
  } while (pageToken);
  console.log('finished retrieving group '+groupKey+' found '+rows.length+' members');
  return rows;
}