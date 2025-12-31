using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Audience;

/// <summary>Represents information for a specific instance of the <see cref="T:Microsoft.Office.Server.Audience.AudienceSite" /> class in addition to the <see cref="T:Microsoft.Office.Server.ServerContext" /> object associated with the portal site.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class AudienceSiteInfo
{
	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UserProfileApplicationProxy;

	private AudienceAccessRights m_AccessRights;

	/// <summary>Gets an instance of <see cref="T:Microsoft.Office.Server.ServerContext" /> object that contains information about the portal site associated with this audience.</summary>
	/// <returns>An instance of the <see cref="T:Microsoft.Office.Server.ServerContext" /> object that contains information about the portal site associated with this audience.</returns>
	[Obsolete("Use SPServiceContext instead.")]
	public ServerContext CurrentServerContext => null;

	internal Microsoft.Office.Server.Administration.UserProfileApplicationProxy UserProfileApplicationProxy => m_UserProfileApplicationProxy;

	/// <summary>Gets the URL for the site with which this audience is associated.</summary>
	/// <returns>String that represents the URL for the site.</returns>
	[Obsolete("SiteURL property is obsolete")]
	public string SiteURL => string.Empty;

	/// <summary>Gets the globally unique identifier (GUID) for the portal site with which this audience is associated.</summary>
	/// <returns>System.Guid that represents the GUID for the site.</returns>
	[Obsolete("SiteGuid property is obsolete")]
	public Guid SiteGuid => Guid.Empty;

	/// <summary>Gets a member of the <see cref="T:Microsoft.Office.Server.Audience.AudienceAccessRights" /> enumeration that indicates the access rights for members of this audience on the portal site.</summary>
	/// <returns>Member of the <see cref="T:Microsoft.Office.Server.Audience.AudienceAccessRights" /> enumeration that indicates the access rights for members of this audience on the portal site.</returns>
	public AudienceAccessRights AccessRights => m_AccessRights;

	[Obsolete("ServerContext parameter is obsolete, use SPServiceContext instead.")]
	public AudienceSiteInfo(ServerContext serverContext, AudienceAccessRights AccessRights)
		: this(serverContext?.ServiceContext, AccessRights)
	{
	}

	public AudienceSiteInfo(SPServiceContext serviceContext, AudienceAccessRights AccessRights)
	{
		if (serviceContext == null)
		{
			throw new ArgumentException(StringResourceManager.GetString("Exception_AudienceSites_cs0"), "serviceContext");
		}
		Initialize(Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext), AccessRights);
	}

	internal AudienceSiteInfo(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, AudienceAccessRights AccessRights)
	{
		if (userProfileApplicationProxy == null)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		Initialize(userProfileApplicationProxy, AccessRights);
	}

	private void Initialize(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, AudienceAccessRights AccessRights)
	{
		m_UserProfileApplicationProxy = userProfileApplicationProxy;
		m_AccessRights = AccessRights;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Audience.AudienceSiteInfo" /> class with the specified access rights and a reference to a <see cref="T:Microsoft.Office.Server.ServerContext" /> object that represents the current portal site.</summary>
	/// <param name="serverContext">Reference to PortalContext object that contains information about this portal site.</param>
	/// <param name="bCentral">true indicates audience information is stored in a central location; otherwise, false.</param>
	/// <param name="bPublic">true indicates audience information for this site is available to other portal sites; otherwise, false.</param>
	/// <param name="AccessRights">Element of the <see cref="T:Microsoft.Office.Server.Audience.AudienceAccessRights" /> enumeration that indicates the level of access to audience information for this portal site.</param>
	[Obsolete("AudienceSiteInfo constructor using the bCentral and bPublic parameters is obsolete")]
	public AudienceSiteInfo(ServerContext serverContext, bool bCentral, bool bPublic, AudienceAccessRights AccessRights)
		: this(serverContext, AccessRights)
	{
	}
}
