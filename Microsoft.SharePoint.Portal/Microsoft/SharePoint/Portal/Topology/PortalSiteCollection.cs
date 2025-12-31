using System;
using System.Collections;
using System.Data.SqlClient;
using System.IO;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class PortalSiteCollection : TopologyObjectCollectionBase
{
	private VirtualServer m_VirtualServer;

	/// <summary>Obsolete.</summary>
	/// <param name="siteId"></param>
	public PortalSite this[Guid siteId]
	{
		get
		{
			PortalSite result = null;
			if (Guid.Empty != siteId)
			{
				SPSite sPSite = TeamSiteCollection.GetSite(base.Farm, siteId);
				try
				{
					if (sPSite != null && UriFormatter.FormatRelativeUri(sPSite.ServerRelativeUrl) == "/")
					{
						result = new PortalSite(base.TopologyManager, sPSite);
						sPSite = null;
					}
				}
				finally
				{
					sPSite?.Close();
				}
			}
			return result;
		}
	}

	/// <summary>Obsolete.</summary>
	/// <param name="siteUrl"></param>
	public PortalSite this[Uri siteUrl]
	{
		get
		{
			if (null == siteUrl)
			{
				throw new ArgumentNullException("siteUrl");
			}
			PortalSite result = null;
			if ("/" == UriFormatter.FormatRelativeUri(siteUrl.AbsolutePath))
			{
				SPSite sPSite = TeamSiteCollection.GetSite(base.Farm, siteUrl);
				try
				{
					if (sPSite != null)
					{
						result = new PortalSite(base.TopologyManager, sPSite);
						sPSite = null;
					}
				}
				finally
				{
					sPSite?.Close();
				}
			}
			return result;
		}
	}

	internal PortalSiteCollection(TopologyManager tm)
		: base(tm)
	{
		m_VirtualServer = null;
	}

	internal PortalSiteCollection(TopologyManager tm, VirtualServer virtualServer)
		: base(tm)
	{
		if (virtualServer == null)
		{
			throw new ArgumentNullException("virtualServer");
		}
		m_VirtualServer = virtualServer;
	}

	/// <summary>Obsolete.</summary>
	protected override SqlDataReader InitializeSqlCollection()
	{
		throw new NotSupportedException();
	}

	/// <summary>Obsolete.</summary>
	/// <param name="dr"></param>
	protected override object CreateSqlCollectionItem(SqlDataReader dr)
	{
		throw new NotSupportedException();
	}

	/// <summary>Obsolete.</summary>
	protected override IEnumerator InitializeCollection()
	{
		if (m_VirtualServer == null)
		{
			SPWebService spWssService = base.Farm.Services.GetValue<SPWebService>();
			if (!(null != spWssService))
			{
				yield break;
			}
			{
				foreach (SPWebApplication spWssWebApplication in spWssService.WebApplications)
				{
					SPSite spSite = spWssWebApplication.Sites["/"];
					if (spSite != null)
					{
						if (IsValidSite(spSite))
						{
							yield return spSite;
						}
						else
						{
							spSite.Close();
						}
					}
				}
				yield break;
			}
		}
		SPWebApplication spWssWebApplication2 = m_VirtualServer.WebApplication;
		if (!(null != spWssWebApplication2))
		{
			yield break;
		}
		SPSite spSite2 = spWssWebApplication2.Sites["/"];
		if (spSite2 != null)
		{
			if (IsValidSite(spSite2))
			{
				yield return spSite2;
			}
			else
			{
				spSite2.Close();
			}
		}
	}

	/// <summary>Obsolete.</summary>
	/// <param name="spSite"></param>
	protected override object CreateCollectionItem(object spSite)
	{
		return new PortalSite(base.TopologyManager, (SPSite)spSite);
	}

	/// <summary>Note   The SharePoint Portal Server 2003 portal creation object model is deprecated in Microsoft Office SharePoint Server 2007. In Office SharePoint Server 2007, portals use the same provisioning process as Microsoft SharePoint Foundation sites. Therefore, any scripted Portal Site creation must be updated to use the Windows SharePoint Services 3.0 site creation APIs. If you want a new vServer, you can use the SharePoint Foundation CreateWebApplication API before you create the site.</summary>
	/// <param name="portalSite"></param>
	public PortalSite Add(PortalSite portalSite)
	{
		if (portalSite == null)
		{
			throw new ArgumentNullException("portalSite");
		}
		portalSite.TopologyManager = base.TopologyManager;
		portalSite.Commit();
		return portalSite;
	}

	/// <summary>Note   The SharePoint Portal Server 2003 portal creation object model is deprecated in Microsoft Office SharePoint Server 2007. In Office SharePoint Server 2007, portals use the same provisioning process as Microsoft SharePoint Foundation sites. Therefore, any scripted Portal Site creation must be updated to use the Windows SharePoint Services 3.0 site creation APIs. If you want a new vServer, you can use the SharePoint Foundation CreateWebApplication API before you create the site.</summary>
	/// <param name="siteId"></param>
	public void Remove(Guid siteId)
	{
		if (Guid.Empty == siteId)
		{
			throw new ArgumentException("Value cannot be Guid.Empty.", "siteId");
		}
		TeamSiteCollection.GetSite(base.Farm, siteId)?.Delete();
	}

	private static bool IsValidSite(SPSite site)
	{
		Guid guid = Guid.Empty;
		if (site != null)
		{
			try
			{
				guid = site.ID;
			}
			catch (FileNotFoundException)
			{
			}
		}
		return Guid.Empty != guid;
	}
}
