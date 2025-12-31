using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents an exception that is thrown when a parameter for a privacy item has a value that is not valid.</summary>
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class PrivacyItemInvalidValueException : PrivacyItemException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PrivacyItemInvalidValueException" /> class.</summary>
	public PrivacyItemInvalidValueException()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PrivacyItemInvalidValueException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	public PrivacyItemInvalidValueException(string msg)
		: base(msg)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PrivacyItemInvalidValueException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="e">Inner exception that is the cause of this exception.</param>
	public PrivacyItemInvalidValueException(string msg, Exception e)
		: base(msg, e)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PrivacyItemInvalidValueException" /> class.</summary>
	/// <param name="info">The SerializationInfo object that holds the serialized object data about the exception being thrown.</param>
	/// <param name="context">The StreamingContext object that contains contextual information about the source or destination.</param>
	protected PrivacyItemInvalidValueException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
