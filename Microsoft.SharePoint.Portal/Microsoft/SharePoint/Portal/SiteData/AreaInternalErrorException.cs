using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.SiteData;

/// <summary>Obsolete. Represents an exception that is thrown when a user attempts to access an internal area.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class AreaInternalErrorException : Exception
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Portal.SiteData.AreaInternalErrorException" /> class.</summary>
	/// <param name="message">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="inner">Not used.</param>
	public AreaInternalErrorException(string message, Exception inner)
		: base(message, inner)
	{
	}
}
