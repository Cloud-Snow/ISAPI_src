using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public class UpdateReadOnlyDatabaseException : UserProfileException
{
	public UpdateReadOnlyDatabaseException()
	{
	}

	public UpdateReadOnlyDatabaseException(string msg)
		: base(msg)
	{
	}

	public UpdateReadOnlyDatabaseException(string msg, Exception e)
		: base(msg, e)
	{
	}

	protected UpdateReadOnlyDatabaseException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
