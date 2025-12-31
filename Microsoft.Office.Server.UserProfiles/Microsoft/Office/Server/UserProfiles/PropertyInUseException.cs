using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents an exception that is thrown when a user attempts to remove a property when the property is used by an audience.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class PropertyInUseException : UserProfileException
{
	private string m_extraInfo;

	/// <summary>Gets extra information concerning the error.</summary>
	/// <returns>The extra information concerning the error.</returns>
	public string ExtraInfo => m_extraInfo;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyInUseException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	public PropertyInUseException(string msg)
		: base(msg)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyInUseException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="e">Inner exception that is the cause of this exception.</param>
	public PropertyInUseException(string msg, Exception e)
		: base(msg, e)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyInUseException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="ExtraInfo">Additional information that explains the <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyInUseException" /> exception.</param>
	public PropertyInUseException(string msg, string ExtraInfo)
		: base(msg)
	{
		m_extraInfo = ExtraInfo;
	}
}
