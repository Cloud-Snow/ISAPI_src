using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.SiteData;

/// <summary>Obsolete. Represents an exception that is thrown when a user attempts to use a provision area.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ProvisionAreaFailureException : Exception
{
	/// <summary>Obsolete. Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Portal.SiteData.ProvisionAreaFailureException" /> class.</summary>
	/// <param name="message">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="inner">Not used.</param>
	public ProvisionAreaFailureException(string message, Exception inner)
		: base(message, inner)
	{
	}
}
