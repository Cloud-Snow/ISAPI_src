using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.Topology;

/// <summary>Note:  This API is included for backward compatibility only. It is not intended for use in future application or solution development.</summary>
[Obsolete]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class TeamSite : TopologyObjectBase, IDisposable
{
	private SPSite m_Site;

	private bool m_Disposed;

	/// <summary>Note:  This API is included for backward compatibility only. It is not intended for use in future application or solution development.</summary>
	protected override SPPersistedObject PersistedObject
	{
		get
		{
			throw new NotSupportedException();
		}
	}

	internal SPSite Site => m_Site;

	internal string Url => UriFormatter.FormatAbsoluteUri(m_Site.Url);

	/// <summary>Note:  This API is included for backward compatibility only. It is not intended for use in future application or solution development.</summary>
	public string UrlPath
	{
		get
		{
			return UriFormatter.FormatRelativeUri(m_Site.ServerRelativeUrl);
		}
		set
		{
			throw new NotSupportedException();
		}
	}

	/// <summary>Note:  This API is included for backward compatibility only. It is not intended for use in future application or solution development.</summary>
	public VirtualServer VirtualServer => new VirtualServer(base.TopologyManager, m_Site.WebApplication);

	/// <summary>Note:  This API is included for backward compatibility only. It is not intended for use in future application or solution development.</summary>
	public Database Database
	{
		get
		{
			return new Database(base.TopologyManager, m_Site.ContentDatabase);
		}
		set
		{
			throw new NotSupportedException();
		}
	}

	/// <summary>Note:  This API is included for backward compatibility only. It is not intended for use in future application or solution development.</summary>
	public override Guid ID => m_Site.ID;

	/// <summary>Note:  This API is included for backward compatibility only. It is not intended for use in future application or solution development.</summary>
	protected override Guid _ID
	{
		get
		{
			return m_Site.ID;
		}
		set
		{
			throw new NotSupportedException();
		}
	}

	/// <summary>Note:  This API is included for backward compatibility only. It is not intended for use in future application or solution development.</summary>
	/// <param name="urlPath"></param>
	/// <param name="virtualServer"></param>
	public TeamSite(string urlPath, VirtualServer virtualServer)
	{
		SPVirtualServer sPVirtualServer = null;
		if (virtualServer == null)
		{
			throw new ArgumentNullException("virtualServer");
		}
		sPVirtualServer = virtualServer.GetSPVirtualServer();
		if (sPVirtualServer == null)
		{
			throw new ArgumentException("Invalid virtual server.", "virtualServer");
		}
		Uri uri = new Uri(sPVirtualServer.Url, urlPath);
		m_Site = new SPSite(uri.AbsoluteUri);
	}

	/// <summary>Note:  This API is included for backward compatibility only. It is not intended for use in future application or solution development.</summary>
	/// <param name="urlPath"></param>
	/// <param name="database"></param>
	public TeamSite(string urlPath, Database database)
	{
		if (database == null)
		{
			throw new ArgumentNullException("database");
		}
		if (database.VirtualServer == null)
		{
			throw new ArgumentNullException("database");
		}
		SPVirtualServer sPVirtualServer = database.VirtualServer.GetSPVirtualServer();
		if (sPVirtualServer == null)
		{
			throw new ArgumentException("Database is not associated with a valid virtual server.", "database");
		}
		Uri uri = new Uri(sPVirtualServer.Url, urlPath);
		m_Site = new SPSite(uri.AbsoluteUri);
	}

	/// <summary>Note:  This API is included for backward compatibility only. It is not intended for use in future application or solution development.</summary>
	/// <param name="tm"></param>
	/// <param name="spSite"></param>
	protected internal TeamSite(TopologyManager tm, SPSite spSite)
		: base(tm)
	{
		if (spSite == null)
		{
			throw new ArgumentNullException("spSite");
		}
		m_Site = spSite;
	}

	public void Dispose()
	{
		Dispose(disposing: true);
		GC.SuppressFinalize(this);
	}

	protected virtual void Dispose(bool disposing)
	{
		if (!m_Disposed)
		{
			if (disposing && m_Site != null)
			{
				m_Site.Dispose();
				m_Site = null;
			}
			m_Disposed = true;
		}
	}
}
