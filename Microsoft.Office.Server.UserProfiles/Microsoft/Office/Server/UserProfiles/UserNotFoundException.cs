using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents an exception that is thrown when an attempt to find the user in the user profile data store fails.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class UserNotFoundException : UserProfileException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserNotFoundException" /> class.</summary>
	/// <param name="msg">Message that explains the reason for the exception.</param>
	public UserNotFoundException(string msg)
		: base(msg)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.UserNotFoundException" /> class.</summary>
	/// <param name="msg">Message that explains the reason for the exception.</param>
	/// <param name="e">A <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfileException" /> object that represents the cause of the exception.</param>
	public UserNotFoundException(string msg, Exception e)
		: base(msg, e)
	{
	}

	internal UserNotFoundException(Microsoft.Office.Server.UserProfiles.UserProfileError error)
		: base(error)
	{
	}

	internal UserNotFoundException(Microsoft.Office.Server.UserProfiles.UserProfileError error, Exception innerException)
		: base(error, innerException)
	{
	}
}
