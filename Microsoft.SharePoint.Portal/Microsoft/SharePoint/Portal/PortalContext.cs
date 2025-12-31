using System;
using System.Security.Permissions;
using System.Text;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.Topology;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal;

/// <summary>Provides run-time support for a portal site.</summary>
[Obsolete("This class is obsolete.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class PortalContext
{
	private PortalFarmContext m_FarmContext;

	private Guid m_SiteId;

	private string m_SiteUrlWithSlash;

	private string m_ServerRelativeUrl;

	private SPWebApplication m_WebApplication;

	private SPContentDatabase m_ContentDatabase;

	private PortalZone m_Zone;

	private string m_SiteIdString;

	private string m_SearchApplicationName;

	private ServerContext m_ServerContext;

	private SqlSession m_SiteSqlSession;

	private SPSite contextSite;

	[Obsolete("Do not use this unless you are calling from v2 backward compatible OM!!!")]
	internal SPSite BackCompatOMOnlySPSiteHack
	{
		get
		{
			if (contextSite == null)
			{
				if (SPContext.Current != null)
				{
					ULS.SendTraceTag(946288743u, ULSCat.msoulscat_SPS_BackwardCompatOM, ULSTraceLevel.Verbose, "We have SPContext.Current, so use SPContext.Current.Site.");
					contextSite = SPContext.Current.Site;
				}
				else
				{
					ULS.SendTraceTag(946288744u, ULSCat.msoulscat_SPS_BackwardCompatOM, ULSTraceLevel.Verbose, "We don't have SPContext.Current, need to open a new SPSite.");
					contextSite = new SPSite(m_SiteId);
				}
				if (contextSite == null)
				{
					throw new Exception("Could not create SPSite");
				}
			}
			return contextSite;
		}
	}

	public static PortalContext Current => PortalApplication.GetContext();

	/// <summary>Gets the GUID of this portal site.</summary>
	/// <returns>A System.Guid object that contains the GUID of this portal site.</returns>
	public Guid SiteId => m_SiteId;

	internal string SiteIdAsString
	{
		get
		{
			if (m_SiteIdString == null)
			{
				m_SiteIdString = m_SiteId.ToString();
			}
			return m_SiteIdString;
		}
	}

	/// <summary>Gets a PortalZone value that indicates the zone of this request.</summary>
	/// <returns>A member of the Microsoft.SharePoint.Portal.PortalZone enumeration that indicates the zone of this portal site.</returns>
	public PortalZone Zone => m_Zone;

	private PortalFarmContext PortalFarmContext => m_FarmContext;

	private SPFarm Farm => SPFarm.Local;

	private SPWebApplication WebApplication => m_WebApplication;

	public ServerContext ServerContext
	{
		get
		{
			if (m_ServerContext == null)
			{
				SetServerContext();
			}
			return m_ServerContext;
		}
	}

	internal Guid CentralSiteId => SiteId;

	public string CentralSiteUrl => SiteUrl;

	public bool IsPersonalPortal => SiteContext.IsMySiteUrl(m_SiteUrlWithSlash, PersonalPortalUrl);

	public string PersonalPortalUrl
	{
		get
		{
			UserProfileApplicationProxy proxy = UserProfileApplicationProxy.GetProxy(ServerContext.ServiceContext);
			if (proxy != null)
			{
				Guid rawPartitionID = UserProfileApplicationProxy.GetRawPartitionID(ServerContext.ServiceContext);
				Guid partitionID = rawPartitionID;
				return proxy.GetMySitePortalUrl(ServerApplication.CurrentUrlZone, partitionID);
			}
			return null;
		}
	}

	/// <summary>Gets the name of the search application for this portal site.</summary>
	/// <returns>A string that contains the name of the search application for this portal site.</returns>
	public string SearchApplicationName
	{
		get
		{
			if (m_SearchApplicationName == null)
			{
				SPServiceContext serviceContext = ServerContext.ServiceContext;
				SearchServiceApplicationProxy proxy = serviceContext.GetDefaultProxy(typeof(SearchServiceApplicationProxy)) as SearchServiceApplicationProxy;
				foreach (SPServiceApplication searchApplication in Microsoft.Office.Server.Search.Administration.SearchService.Service.SearchApplications)
				{
					SearchServiceApplication searchServiceApplication = searchApplication as SearchServiceApplication;
					if (searchServiceApplication != null && searchServiceApplication.IsConnected(proxy))
					{
						m_SearchApplicationName = searchServiceApplication.ApplicationName;
						break;
					}
				}
			}
			return m_SearchApplicationName;
		}
	}

	public string LocalSearchApplicationName => SearchApplicationName;

	/// <summary>Gets the URL of this portal site.</summary>
	/// <returns>String that contains the URL of this portal site.</returns>
	public string SiteUrl => m_SiteUrlWithSlash;

	/// <summary>Gets the absolute path of the front-end Web server.</summary>
	/// <returns>A string that contains the absolute path of the front-end Web server.</returns>
	public string SiteUrlPath => m_ServerRelativeUrl;

	/// <summary>Gets the URL of the document workspace associated with the portal site.</summary>
	/// <returns>String that contains the URL of the document workspace associated with the portal site.</returns>
	public string WorkspaceUrl => null;

	/// <summary>Gets the address of the Simple Mail Transfer Protocol (SMTP) server associated with this portal site.</summary>
	/// <returns>A string that contains the address of the SMTP server associated with this portal site.</returns>
	public string SmtpServerAddress
	{
		get
		{
			string result = null;
			SPOutboundMailServiceInstance outboundMailServiceInstance = WebApplication.OutboundMailServiceInstance;
			if (null != outboundMailServiceInstance)
			{
				SPServer server = outboundMailServiceInstance.Server;
				if (null != server)
				{
					result = server.Name;
				}
			}
			return result;
		}
	}

	/// <summary>Gets the encoding type used for e-mail message bodies.</summary>
	/// <returns>A System.Text.Encoding object that represents the encoding type used for e-mail message bodies.</returns>
	public Encoding MailEncoding => Encoding.GetEncoding(WebApplication.OutboundMailCodePage);

	/// <summary>Gets the "From" address used for e-mail notifications.</summary>
	/// <returns>A string that contains the "From" address used for e-mail notifications.</returns>
	public string FromAddress => WebApplication.OutboundMailSenderAddress;

	/// <summary>Gets the reply to address used for e-mail notifications.</summary>
	/// <returns>A string that contains the Reply-To address used for e-mail notifications.</returns>
	public string ReplyToAddress => WebApplication.OutboundMailReplyToAddress;

	/// <summary>Gets the address of the job server.</summary>
	/// <returns>A string that contains the address of the job server.</returns>
	[Obsolete("JobServerAddress is no longer supported; Use the SearchServiceInstance.Server.Address property on the SearchServiceApplication class instead.", false)]
	public string JobServerAddress
	{
		get
		{
			SearchContext context = SearchContext.GetContext(ServerContext.ServiceContext, cached: true);
			SearchServiceApplication searchApplication = context.SearchApplication;
			SearchServiceInstance searchServiceInstance = ((searchApplication != null) ? searchApplication.AdminComponent.Server : null);
			if (null == searchServiceInstance || null == searchServiceInstance.Server)
			{
				return null;
			}
			return searchServiceInstance.Server.Address;
		}
	}

	internal ServiceAddressCollection SearchServerAddresses => PortalFarmContext.SearchServerAddresses;

	internal ServiceAddressCollection IndexServerAddresses => PortalFarmContext.IndexServerAddresses;

	internal SqlSession SiteSqlSession
	{
		get
		{
			if (m_SiteSqlSession == null)
			{
				SPContentDatabase contentDatabase = m_ContentDatabase;
				if (null != contentDatabase)
				{
					SqlConnectionString sqlConnectionString = new SqlConnectionString(contentDatabase.DatabaseConnectionString);
					m_SiteSqlSession = new SqlSession(sqlConnectionString);
				}
			}
			return m_SiteSqlSession;
		}
	}

	internal SqlSession UserProfileSqlSession
	{
		get
		{
			if (ServerContext == null)
			{
				return null;
			}
			UserProfileApplicationProxy proxy = UserProfileApplicationProxy.GetProxy(ServerContext.ServiceContext);
			if (null == proxy)
			{
				return null;
			}
			string dbSchema;
			return proxy.GetProfileDatabaseSqlSession(out dbSchema);
		}
	}

	internal PortalContext(PortalFarmContext farmContext, SPSite site, PortalZone zone)
	{
		if (farmContext == null)
		{
			throw new ArgumentNullException("farmContext");
		}
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		m_FarmContext = farmContext;
		m_SiteId = site.ID;
		m_WebApplication = site.WebApplication;
		m_ContentDatabase = site.ContentDatabase;
		m_Zone = zone;
		m_SiteUrlWithSlash = site.Url + '/';
		m_ServerRelativeUrl = site.ServerRelativeUrl;
	}

	/// <summary>Gets the context-sensitive URL for the specified canonical URL.</summary>
	/// <returns>A string that contains the context-sensitive URL derived from the specified canonical URL.</returns>
	/// <param name="canonicalUrl">A canonical URL for a portal site.</param>
	public string GetMappedUrl(string canonicalUrl)
	{
		return PortalApplication.GetMappedUrl(canonicalUrl, m_Zone);
	}

	private void SetServerContext()
	{
		using SPSite site = new SPSite(SiteId);
		m_ServerContext = ServerContext.GetContext(site);
	}
}
