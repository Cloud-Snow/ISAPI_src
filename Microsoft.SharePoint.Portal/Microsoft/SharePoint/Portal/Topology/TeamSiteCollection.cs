using System;
using System.Collections;
using System.Data.SqlClient;
using System.IO;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Note:  This API is included for backward compatibility only. It is not intended for use in future application or solution development.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class TeamSiteCollection : TopologyObjectCollectionBase
{
	/// <summary>Note:  This API is included for backward compatibility only. It is not intended for use in future application or solution development.</summary>
	/// <param name="siteId"></param>
	public TeamSite this[Guid siteId]
	{
		get
		{
			TeamSite result = null;
			SPSite site = GetSite(base.Farm, siteId);
			if (site != null)
			{
				result = new TeamSite(base.TopologyManager, site);
			}
			return result;
		}
	}

	internal TeamSiteCollection(TopologyManager tm)
		: base(tm)
	{
	}

	/// <summary>Note:  This API is included for backward compatibility only. It is not intended for use in future application or solution development.</summary>
	protected override SqlDataReader InitializeSqlCollection()
	{
		throw new NotSupportedException();
	}

	/// <summary>Note:  This API is included for backward compatibility only. It is not intended for use in future application or solution development.</summary>
	/// <param name="dr"></param>
	protected override object CreateSqlCollectionItem(SqlDataReader dr)
	{
		throw new NotSupportedException();
	}

	/// <summary>Note:  This API is included for backward compatibility only. It is not intended for use in future application or solution development.</summary>
	protected override IEnumerator InitializeCollection()
	{
		SPGlobalAdmin spGlobalAdmin = new SPGlobalAdmin();
		try
		{
			foreach (SPVirtualServer spVirtualServer in spGlobalAdmin.VirtualServers)
			{
				foreach (SPSite site in spVirtualServer.Sites)
				{
					yield return site;
				}
			}
		}
		finally
		{
			spGlobalAdmin.Close();
		}
	}

	/// <summary>Note:  This API is included for backward compatibility only. It is not intended for use in future application or solution development.</summary>
	/// <param name="spSite"></param>
	protected override object CreateCollectionItem(object spSite)
	{
		return new TeamSite(base.TopologyManager, (SPSite)spSite);
	}

	/// <summary>Note:  This API is included for backward compatibility only. It is not intended for use in future application or solution development.</summary>
	/// <param name="teamSite"></param>
	public TeamSite Add(TeamSite teamSite)
	{
		throw new NotSupportedException();
	}

	/// <summary>Note:  This API is included for backward compatibility only. It is not intended for use in future application or solution development.</summary>
	/// <param name="siteId"></param>
	public void Remove(Guid siteId)
	{
		if (Guid.Empty == siteId)
		{
			throw new ArgumentException("Value cannot be Guid.Empty.", "siteId");
		}
		SPSite site = GetSite(base.Farm, siteId);
		try
		{
			site?.Delete();
		}
		finally
		{
			site.Close();
		}
	}

	internal static SPSite GetSite(SPFarm farm, Guid siteId)
	{
		SPSite sPSite = null;
		if (Guid.Empty != siteId)
		{
			string text = null;
			try
			{
				sPSite = new SPSite(siteId);
				text = sPSite.ServerRelativeUrl;
			}
			catch (FileNotFoundException)
			{
			}
			if (sPSite != null && text == null)
			{
				sPSite.Close();
				sPSite = null;
			}
		}
		return sPSite;
	}

	internal static SPSite GetSite(SPFarm farm, Uri siteUri)
	{
		SPSite sPSite = null;
		if (null != siteUri)
		{
			Guid guid = Guid.Empty;
			try
			{
				sPSite = new SPSite(siteUri.AbsoluteUri);
				guid = sPSite.ID;
			}
			catch (FileNotFoundException)
			{
			}
			if (sPSite != null && Guid.Empty == guid)
			{
				sPSite.Close();
				sPSite = null;
			}
		}
		return sPSite;
	}
}
