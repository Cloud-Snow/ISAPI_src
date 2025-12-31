using System;
using System.Collections;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Use classes in the <see cref="N:Microsoft.SharePoint.Administration" /> namespace in Windows SharePoint Services 3.0 instead.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class PortalUrlCollection : TopologyObjectCollectionBase
{
	private SPAlternateUrlCollectionManager m_UrlManager;

	/// <summary>Obsolete.</summary>
	/// <param name="portalUrlId"></param>
	public PortalUrl this[Guid portalUrlId]
	{
		get
		{
			SPAlternateUrlCollection value = m_UrlManager.GetValue<SPAlternateUrlCollection>(portalUrlId);
			if (null == value)
			{
				return null;
			}
			return new PortalUrl(base.TopologyManager, value);
		}
	}

	/// <summary>Obsolete.</summary>
	/// <param name="url"></param>
	public PortalUrl this[Uri url]
	{
		get
		{
			SPAlternateUrl sPAlternateUrl = m_UrlManager.LookupAlternateUrl(url);
			if (sPAlternateUrl == null || null == sPAlternateUrl.Collection)
			{
				return null;
			}
			return new PortalUrl(base.TopologyManager, sPAlternateUrl.Collection);
		}
	}

	internal PortalUrlCollection(TopologyManager tm)
		: base(tm)
	{
		SPFarm local = SPFarm.Local;
		if (null == local)
		{
			throw new ApplicationException("Farm is not properly configured.");
		}
		m_UrlManager = local.AlternateUrlCollections;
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
		foreach (SPAlternateUrlCollection item in m_UrlManager)
		{
			yield return item;
		}
	}

	/// <summary>Obsolete.</summary>
	/// <param name="obj"></param>
	protected override object CreateCollectionItem(object obj)
	{
		return new PortalUrl(base.TopologyManager, (SPAlternateUrlCollection)obj);
	}

	/// <summary>Note   The PortalUrl constructor throws an InvalidOperationException when you try to create a portal URL with a URL name that already exists. To avoid this issue, use a try/catch block around any PortalUrl constructors.</summary>
	/// <param name="portalUrl"></param>
	public PortalUrl Add(PortalUrl portalUrl)
	{
		if (portalUrl == null)
		{
			throw new ArgumentNullException("portalUrl");
		}
		portalUrl.TopologyManager = base.TopologyManager;
		portalUrl.Commit();
		return portalUrl;
	}

	/// <summary>Obsolete.</summary>
	/// <param name="portalUrlId"></param>
	public void Remove(Guid portalUrlId)
	{
		if (Guid.Empty == portalUrlId)
		{
			throw new ArgumentException("Value cannot be Guid.Empty.", "portalUrlId");
		}
		m_UrlManager.Remove(portalUrlId);
	}
}
