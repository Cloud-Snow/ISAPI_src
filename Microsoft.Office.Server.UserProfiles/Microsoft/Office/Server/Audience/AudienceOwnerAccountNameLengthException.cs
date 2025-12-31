using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Audience;

/// <summary>Represents an exception thrown when the length of the owner account name exceeds 400 characters.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class AudienceOwnerAccountNameLengthException : AudienceException
{
	/// <param name="Message"></param>
	public AudienceOwnerAccountNameLengthException(string Message)
		: base(Message)
	{
	}

	/// <param name="Message"></param>
	/// <param name="e"></param>
	public AudienceOwnerAccountNameLengthException(string Message, Exception e)
		: base(Message)
	{
	}
}
