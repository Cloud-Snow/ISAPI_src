using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Security;

/// <summary>Obsolete. Use classes in the <see cref="N:Microsoft.SharePoint" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class SecurityInternalErrorException : Exception
{
	/// <summary>Obsolete.</summary>
	/// <param name="message"></param>
	/// <param name="inner"></param>
	public SecurityInternalErrorException(string message, Exception inner)
		: base(message, inner)
	{
	}
}
