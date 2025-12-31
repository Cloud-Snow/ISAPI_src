using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Audience;

/// <summary>Represents an entry point for accessing the audience associated with a portal site.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class AudienceSite
{
	private AudienceManager m_AudienceManager;

	private AudienceSiteInfo m_AudienceSiteInfo;

	/// <summary>Gets the URL for the site with which this audience is associated.</summary>
	/// <returns>String that represents the URL for the site.</returns>
	[Obsolete("SiteURL property is obsolete")]
	public string SiteURL => m_AudienceSiteInfo.SiteURL;

	/// <summary>Gets the globally unique identifier (GUID) for the portal site associated with this audience. </summary>
	/// <returns>System.Guid object that represents the GUID for the portal site associated with this audience.</returns>
	[Obsolete("SiteGuid property is obsolete")]
	public Guid SiteGuid => m_AudienceSiteInfo.SiteGuid;

	/// <summary>Gets a member of the <see cref="T:Microsoft.Office.Server.Audience.AudienceAccessRights" /> enumeration that specifies the access rights for members of this audience on the portal site.</summary>
	/// <returns>A member of the <see cref="T:Microsoft.Office.Server.Audience.AudienceAccessRights" /> enumeration that specifies the access rights for members of this audience on the portal site.</returns>
	public AudienceAccessRights AccessRights => m_AudienceSiteInfo.AccessRights;

	/// <summary>Gets an <see cref="T:Microsoft.Office.Server.Audience.AudienceCollection" /> object that contains information about portal sites associated with this audience.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Audience.AudienceCollection" /> object that contains information about sites associated with this audience.</returns>
	public AudienceCollection Audiences => new AudienceCollection(m_AudienceManager, m_AudienceSiteInfo);

	internal AudienceSite(AudienceManager Manager, AudienceSiteInfo AudienceSiteInfo)
	{
		m_AudienceManager = Manager;
		m_AudienceSiteInfo = AudienceSiteInfo;
	}
}
