using System;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents an exception that is thrown when a user attempts to instantiate a PrivacyPolicy class, and the creation fails.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class PrivacyPolicyException : ApplicationException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PrivacyPolicyException" /> class.</summary>
	public PrivacyPolicyException()
		: this("Exception is thrown from privacy policy internal execution!")
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PrivacyPolicyException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	public PrivacyPolicyException(string msg)
		: this(msg, null)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PrivacyPolicyException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="e">Inner exception that is the cause of this exception.</param>
	[FileIOPermission(SecurityAction.Assert, AllFiles = FileIOPermissionAccess.PathDiscovery)]
	public PrivacyPolicyException(string msg, Exception e)
		: base(msg, e)
	{
		base.Source = Assembly.GetAssembly(GetType()).GetName().Name;
	}
}
