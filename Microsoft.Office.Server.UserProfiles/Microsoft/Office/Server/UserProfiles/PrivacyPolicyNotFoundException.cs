using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents an exception that is thrown when an attempt to find a privacy policy fails.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class PrivacyPolicyNotFoundException : PrivacyPolicyException
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PrivacyPolicyNotFoundException" /> class. </summary>
	public PrivacyPolicyNotFoundException()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PrivacyPolicyNotFoundException" /> class. </summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	public PrivacyPolicyNotFoundException(string msg)
		: base(msg)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PrivacyPolicyNotFoundException" /> class. </summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="e">Inner exception that is the cause of this exception.</param>
	public PrivacyPolicyNotFoundException(string msg, Exception e)
		: base(msg, e)
	{
	}
}
