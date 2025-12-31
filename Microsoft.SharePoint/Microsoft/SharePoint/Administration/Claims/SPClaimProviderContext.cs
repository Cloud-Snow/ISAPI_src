using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration.Claims;

[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPClaimProviderContext
{
	private bool m_isFullWindowsToken;

	public bool IsFullWindowsToken
	{
		get
		{
			return m_isFullWindowsToken;
		}
		internal set
		{
			m_isFullWindowsToken = value;
		}
	}

	internal SPClaimProviderContext()
	{
	}
}
