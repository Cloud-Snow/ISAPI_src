using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents the search service instance for a Shared Services Provider (SSP). </summary>
[Guid("E4CCCDDF-F320-479F-9EFD-588F4EC91C84")]
[Obsolete("This class is obsolete now. Please use SearchServiceApplication and SearchServiceApplicationProxy instead.")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SearchContext
{
	private ServerContext serverContext;

	private SPServiceContext serviceContext;

	private SearchServiceApplication searchApplication;

	private string name;

	private Microsoft.Office.Server.Search.Administration.ConsumerCollection consumers;

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.Search.Administration.SearchContext" /> instance for the current request.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.SearchContext" /> object representing the instance for the current request.</returns>
	public static SearchContext Current => GetContext(SPServiceContext.Current, cached: true);

	/// <summary>Gets the server context for a Shared Services Provider (SSP).</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.ServerContext" /> object representing the SSP's server context.</returns>
	[Obsolete("This property is deprecated.")]
	public ServerContext ServerContext => serverContext;

	internal SPServiceContext ServiceContext => serviceContext;

	/// <summary>Gets the name of the search context.</summary>
	/// <returns>A string containing the search context name.</returns>
	public string Name
	{
		get
		{
			if (!(searchApplication == null))
			{
				return searchApplication.ApplicationName;
			}
			return name;
		}
	}

	/// <summary>Gets a Boolean value indicating whether the Search service is configured to be diacritic sensitive.</summary>
	/// <returns>true if the Search service is configured to be sensitive to diacritics; otherwise, false.</returns>
	public bool DiacriticSensitive
	{
		get
		{
			if (searchApplication == null)
			{
				throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_NoSearchApplication));
			}
			return searchApplication.DiacriticSensitive;
		}
	}

	/// <summary>Gets a Boolean value indicating whether query logging is enabled.</summary>
	/// <returns>true if query logging is enabled; otherwise, false.</returns>
	public bool QueryLoggingEnabled
	{
		get
		{
			if (searchApplication == null)
			{
				throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_NoSearchApplication));
			}
			return searchApplication.QueryLoggingEnabled;
		}
	}

	public string AlertNotificationFormat
	{
		get
		{
			if (searchApplication == null)
			{
				throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_NoSearchApplication));
			}
			return searchApplication.AlertNotificationFormat;
		}
	}

	public int AlertNotificationQuota
	{
		get
		{
			if (searchApplication == null)
			{
				throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_NoSearchApplication));
			}
			return searchApplication.AlertNotificationQuota;
		}
	}

	internal string ApplicationName => Name;

	internal string DisplayName
	{
		get
		{
			if (!(SearchApplication == null))
			{
				return SearchApplication.Name;
			}
			return name;
		}
	}

	internal bool IsConfigurationOnline
	{
		get
		{
			ULS.SendTraceTag(1684747060u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "IsConfigurationOnline: Search application '{0}' status is '{1}'. Search application database status is '{2}'.", (SearchApplication == null) ? "none" : SearchApplication.Name, (SearchApplication == null) ? "none" : SearchApplication.Status.ToString(), (SearchApplication == null || SearchApplication.SearchAdminDatabase == null) ? "none" : SearchApplication.SearchAdminDatabase.Status.ToString());
			if (SearchApplication != null && SearchApplication.Status == SPObjectStatus.Online && SearchApplication.SearchAdminDatabase != null && SearchApplication.SearchAdminDatabase.Status == SPObjectStatus.Online)
			{
				return true;
			}
			return false;
		}
	}

	public SearchServiceApplication SearchApplication => searchApplication;

	internal SearchAdminDatabase SearchAdminDatabase
	{
		get
		{
			if (!(searchApplication == null))
			{
				return searchApplication.SearchAdminDatabase;
			}
			return null;
		}
	}

	internal Microsoft.Office.Server.Search.Administration.ConsumerCollection Consumers
	{
		get
		{
			if (consumers == null)
			{
				consumers = new Microsoft.Office.Server.Search.Administration.ConsumerCollection(new Scopes(searchApplication));
			}
			return consumers;
		}
	}

	public static SearchContext GetCurrent(bool cached)
	{
		return GetContext(SPServiceContext.Current, cached);
	}

	/// <summary>Gets the search context instance for the <see cref="T:Microsoft.Office.Server.Administration.ServerContext" /> object. </summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.SearchContext" /> object representing the search context for the Shared Services Provider.</returns>
	/// <param name="serverContext">A <see cref="T:Microsoft.Office.Server.Administration.ServerContext" /> object representing the server context for the Shared Services Provider.</param>
	[Obsolete("This method is deprecated. Use GetContext(SearchServiceApplication app).")]
	public static SearchContext GetContext(ServerContext serverContext)
	{
		return GetContext(serverContext, cached: true);
	}

	/// <summary>Gets the search context instance for the specified <see cref="T:Microsoft.SharePoint.SPSite" /> object.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.SearchContext" /> object.</returns>
	/// <param name="site"></param>
	public static SearchContext GetContext(SPSite site)
	{
		return GetContext(site, cached: true);
	}

	/// <summary>Gets the search context instance for the specified search application name.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.SearchContext" /> object.</returns>
	/// <param name="searchApplicationName">A string specifying the search application name.</param>
	public static SearchContext GetContext(string searchApplicationName)
	{
		return new SearchContext(searchApplicationName);
	}

	public static SearchContext GetContext(SearchServiceApplication searchApplication)
	{
		return GetContext(searchApplication, cached: true);
	}

	/// <summary>Resets the content index.</summary>
	/// <param name="disableAlerts">true indicates that search alerts should be disabled during the reset; otherwise, false if alerts should not be disabled.</param>
	public void Reset(bool disableAlerts)
	{
		if (searchApplication == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_NoSearchApplication));
		}
		searchApplication.Reset(disableAlerts);
	}

	/// <summary>Sets the value of the <see cref="P:Microsoft.Office.Server.Search.Administration.SearchContext.DiacriticSensitive" /> property of the <see cref="T:Microsoft.Office.Server.Search.Administration.SearchContext" /> class.</summary>
	/// <param name="diacriticSensitive">true if diacritic sensitivity is enabled; otherwise, false.</param>
	public void UpdateDiacriticSensitive(bool diacriticSensitive)
	{
		if (searchApplication == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_NoSearchApplication));
		}
		searchApplication.DiacriticSensitive = diacriticSensitive;
		searchApplication.Update();
	}

	/// <summary>Sets the value of the <see cref="P:Microsoft.Office.Server.Search.Administration.SearchContext.QueryLoggingEnabled" /> property for the <see cref="T:Microsoft.Office.Server.Search.Administration.SearchContext" /> class.</summary>
	/// <param name="enableQueryLogging">Specify true to enable query logging; otherwise, false to disable query logging.</param>
	public void UpdateQueryLoggingEnabled(bool enableQueryLogging)
	{
		if (searchApplication == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_NoSearchApplication));
		}
		searchApplication.QueryLoggingEnabled = enableQueryLogging;
		searchApplication.Update();
	}

	/// <summary>Updates the format of alert notifications for search results.</summary>
	/// <param name="alertNotificationFormat">A string specifying the alert notification format.</param>
	public void UpdateAlertNotificationFormat(string alertNotificationFormat)
	{
		if (searchApplication == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_NoSearchApplication));
		}
		searchApplication.AlertNotificationFormat = alertNotificationFormat;
		searchApplication.Update();
	}

	public void UpdateAlertNotificationQuota(int alertNotificationQuota)
	{
		if (searchApplication == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_NoSearchApplication));
		}
		searchApplication.AlertNotificationQuota = alertNotificationQuota;
		searchApplication.Update();
	}

	internal static SearchContext GetContext(SPSite site, bool cached)
	{
		SearchContext context = GetContext(SPServiceContext.GetContext(site), cached);
		if (context.SearchApplication == null)
		{
			context = GetContext(ServerContext.GetContext(site), cached);
		}
		context.serverContext = ServerContext.GetContext(site);
		return context;
	}

	internal static SearchContext GetContext(SPServiceContext serviceContext, bool cached)
	{
		if (serviceContext == null)
		{
			return null;
		}
		return new SearchContext(serviceContext, cached);
	}

	[Obsolete("This method is deprecated. Use GetContext(SearchServiceApplication app).")]
	internal static SearchContext GetContext(ServerContext serverContext, bool cached)
	{
		return GetContext(serverContext.ServiceContext, cached);
	}

	public static SearchContext GetContext(SearchServiceApplication searchApplication, bool cached)
	{
		return new SearchContext(searchApplication, cached);
	}

	private SearchContext(SearchServiceApplication searchApp, bool cached)
	{
		searchApplication = searchApp;
		if (!cached && searchApplication != null)
		{
			searchApplication = searchApplication.Clone() as SearchServiceApplication;
		}
	}

	private SearchContext(SPServiceContext serviceContext, bool cached)
	{
		this.serviceContext = serviceContext;
		SPServiceApplicationProxy defaultProxy = serviceContext.GetDefaultProxy(typeof(SearchServiceApplicationProxy));
		SearchServiceApplicationProxy searchServiceApplicationProxy = defaultProxy as SearchServiceApplicationProxy;
		if (searchServiceApplicationProxy != null)
		{
			foreach (SPServiceApplication searchApplication in SearchService.Service.SearchApplications)
			{
				SearchServiceApplication searchServiceApplication = searchApplication as SearchServiceApplication;
				if (searchServiceApplication != null && searchServiceApplication.IsConnected(searchServiceApplicationProxy))
				{
					this.searchApplication = searchServiceApplication;
				}
			}
		}
		if (!cached && this.searchApplication != null)
		{
			this.searchApplication = this.searchApplication.Clone() as SearchServiceApplication;
		}
	}

	private SearchContext(string searchApplicationName)
	{
		if (searchApplicationName == null || searchApplicationName.Trim().Length == 0)
		{
			throw new ArgumentNullException("searchApplicationName");
		}
		searchApplication = SearchServiceApplication.GetApplicationByName(searchApplicationName, cached: true);
		if (searchApplication == null)
		{
			name = searchApplicationName;
		}
	}
}
