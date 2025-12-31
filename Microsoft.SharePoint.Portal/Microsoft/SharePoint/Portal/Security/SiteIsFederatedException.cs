using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Security;

/// <summary>Obsolete. Use classes in the <see cref="N:Microsoft.SharePoint" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete("This exception is obsolete.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class SiteIsFederatedException : Exception
{
	private string m_SiteName;

	private PortalRight m_Rights;

	/// <summary>Obsolete.</summary>
	public string SiteName => m_SiteName;

	/// <summary>Obsolete.</summary>
	public PortalRight Rights => m_Rights;

	/// <summary>Obsolete.</summary>
	/// <param name="message"></param>
	/// <param name="SiteName"></param>
	/// <param name="Rights"></param>
	/// <param name="inner"></param>
	public SiteIsFederatedException(string message, string SiteName, PortalRight Rights, Exception inner)
		: base(message, inner)
	{
		m_SiteName = SiteName;
		m_Rights = Rights;
	}
}
