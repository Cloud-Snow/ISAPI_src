using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Thrown when user's right to update organization's parent has not been confirmed.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public class InvalidUpdateOperationException : UserProfileException
{
	public InvalidUpdateOperationException()
	{
	}

	/// <param name="msg"></param>
	public InvalidUpdateOperationException(string msg)
		: base(msg)
	{
	}

	/// <param name="msg"></param>
	/// <param name="e"></param>
	public InvalidUpdateOperationException(string msg, Exception e)
		: base(msg, e)
	{
	}

	/// <param name="i"></param>
	/// <param name="c"></param>
	protected InvalidUpdateOperationException(SerializationInfo i, StreamingContext c)
		: base(i, c)
	{
	}
}
