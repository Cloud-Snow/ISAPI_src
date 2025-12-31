using System;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class DatabaseCapacityException : Exception
{
	private string m_Message;

	private TeamSite m_TeamSite;

	/// <summary>Note:  This API is included for backward compatibility only. It is not intended for use in future application or solution development. Gets the <see cref="T:Microsoft.SharePoint.Portal.Topology.TeamSite" /> object associated with the exception.</summary>
	/// <returns>The Microsoft.SharePoint.Portal.Topology.TeamSite property associated with the exception.</returns>
	public TeamSite TeamSite => m_TeamSite;

	/// <summary>Obsolete.</summary>
	/// <returns>A string that describes the cause of the exception.</returns>
	public override string Message => m_Message;

	internal DatabaseCapacityException(TeamSite teamSite, Exception innerException)
		: base(null, innerException)
	{
		if (teamSite == null)
		{
			throw new ArgumentNullException("teamSite");
		}
		m_TeamSite = teamSite;
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.AppendFormat("No database with sufficient capacity could be found to provision team site '{0}'.", m_TeamSite.UrlPath);
		m_Message = stringBuilder.ToString();
	}
}
