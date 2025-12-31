using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents an exception that is thrown when an attempt to create a privacy item fails because that particular privacy item entry already exists.</summary>
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class PrivacyItemExistsException : PrivacyItemException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PrivacyItemExistsException" /> class.</summary>
	public PrivacyItemExistsException()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PrivacyItemExistsException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	public PrivacyItemExistsException(string msg)
		: base(msg)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PrivacyItemExistsException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="e">Inner exception that is the cause of this exception.</param>
	public PrivacyItemExistsException(string msg, Exception e)
		: base(msg, e)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PrivacyItemExistsException" /> class.</summary>
	/// <param name="info">The SerializationInfo object that holds the serialized object data about the exception being thrown.</param>
	/// <param name="context">The StreamingContext object that contains contextual information about the source or destination.</param>
	protected PrivacyItemExistsException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
