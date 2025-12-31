using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents an exception that is thrown when a parameter has a value that is not valid.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class PropertyInvalidValueException : UserProfileException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyInvalidValueException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	public PropertyInvalidValueException(string msg)
		: base(msg)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyInvalidValueException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="e">Inner exception that is the cause of this exception.</param>
	public PropertyInvalidValueException(string msg, Exception e)
		: base(msg, e)
	{
	}
}
