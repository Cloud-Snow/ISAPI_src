using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Security;

/// <summary>Obsolete. Use classes in the <see cref="N:Microsoft.SharePoint" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class UserNotFoundException : Exception
{
	private string m_username;

	/// <summary>Obsolete.</summary>
	public string username => m_username;

	/// <summary>Obsolete.</summary>
	/// <param name="message"></param>
	/// <param name="username"></param>
	/// <param name="inner"></param>
	public UserNotFoundException(string message, string username, Exception inner)
		: base(message, inner)
	{
		m_username = username;
	}
}
