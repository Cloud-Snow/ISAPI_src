using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class UserProfileDatabaseReadOnlyException : UserProfileException
{
	public UserProfileDatabaseReadOnlyException(Exception e)
		: base(Microsoft.Office.Server.UserProfiles.UserProfileError.DatabaseReadOnly, e)
	{
	}

	public UserProfileDatabaseReadOnlyException()
		: base(Microsoft.Office.Server.UserProfiles.UserProfileError.DatabaseReadOnly)
	{
	}
}
