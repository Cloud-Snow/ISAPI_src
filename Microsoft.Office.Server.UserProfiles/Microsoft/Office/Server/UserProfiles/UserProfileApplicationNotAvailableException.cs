using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents the exception that is thrown whenever a user profile application does not exist or is not running.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class UserProfileApplicationNotAvailableException : UserProfileException
{
	public UserProfileApplicationNotAvailableException()
		: this(StringResourceManager.GetString("Exception_UserProfileGlobal_ApplicationNotAvailable"))
	{
	}

	/// <param name="msg"></param>
	public UserProfileApplicationNotAvailableException(string msg)
		: base(msg)
	{
	}

	/// <param name="msg"></param>
	/// <param name="e"></param>
	public UserProfileApplicationNotAvailableException(string msg, Exception e)
		: base(msg, e)
	{
	}

	/// <param name="i"></param>
	/// <param name="c"></param>
	protected UserProfileApplicationNotAvailableException(SerializationInfo i, StreamingContext c)
		: base(i, c)
	{
	}
}
