using System;
using System.Security;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Security;

/// <summary>Obsolete. Use classes in the <see cref="N:Microsoft.SharePoint" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete("This exception is obsolete.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class AccessDeniedException : SecurityException
{
	private PortalRight m_rights;

	/// <summary>Obsolete.</summary>
	public PortalRight rights => m_rights;

	/// <summary>Obsolete.</summary>
	/// <param name="message"></param>
	/// <param name="rights"></param>
	/// <param name="inner"></param>
	public AccessDeniedException(string message, PortalRight rights, Exception inner)
		: base(message, inner)
	{
		m_rights = rights;
	}
}
