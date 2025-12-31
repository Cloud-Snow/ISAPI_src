using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.SiteData;

/// <summary>Obsolete.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class WebOutOfSyncException : Exception
{
	/// <summary>Obsolete.</summary>
	/// <param name="message"></param>
	/// <param name="inner"></param>
	public WebOutOfSyncException(string message, Exception inner)
		: base(message, inner)
	{
	}
}
