using System;
using System.Reflection;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents an exception that is thrown when a user attempts to instantiate a PrivacyItem class, and the creation fails.</summary>
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class PrivacyItemException : Exception
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PrivacyItemException" /> class.</summary>
	public PrivacyItemException()
		: this(null, null)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PrivacyItemException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	public PrivacyItemException(string msg)
		: this(msg, null)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PrivacyItemException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="e">Inner exception that is the cause of this exception.</param>
	public PrivacyItemException(string msg, Exception e)
		: base(msg, e)
	{
		base.Source = Assembly.GetAssembly(GetType()).GetName().Name;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PrivacyItemException" /> class.</summary>
	/// <param name="info">The SerializationInfo object that holds the serialized object data about the exception being thrown.</param>
	/// <param name="context">The StreamingContext object that contains contextual information about the source or destination.</param>
	protected PrivacyItemException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
	}
}
