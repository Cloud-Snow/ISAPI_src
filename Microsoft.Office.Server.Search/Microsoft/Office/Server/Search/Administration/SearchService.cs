using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Linq;
using System.Net;
using System.Net.NetworkInformation;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Ceres.CoreServices.Tools.Management.Client;
using Microsoft.Ceres.SearchCore.Admin;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration.Health;
using Microsoft.Office.Server.Search.Administration.TopologyExport;
using Microsoft.Office.Server.Search.Monitoring;
using Microsoft.Office.Server.Search.SharepointIsolation;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Administration.Health;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Represents an instance of the search service.</summary>
[Guid("2103BB96-91C9-425F-AB99-501C505736CA")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class SearchService : SPWindowsService, IBackupRestore
{
	[Persisted]
	private string contactEmail = string.Empty;

	[Persisted]
	private int connectionTimeout = 60;

	[Persisted]
	private int acknowledgementTimeout = 60;

	[Persisted]
	private ProxyType proxyType;

	[Persisted]
	private Uri proxyServer;

	[Persisted]
	private bool proxyBypassLocal = true;

	[Persisted]
	private string[] proxyBypassAddresses = new string[0];

	[Persisted]
	private string proxyUserName = string.Empty;

	[Persisted]
	private string proxyPassword = string.Empty;

	[Persisted]
	private string proxyDomain = string.Empty;

	[Persisted]
	private bool useProxyForFederation;

	[Persisted]
	private bool useProxyForFederationInitialized;

	[Persisted]
	private string internetIdentity = "Mozilla/4.0 (compatible; MSIE 4.01; Windows NT; MS Search 6.0 Robot)";

	[Persisted]
	internal SearchPerformanceLevel perfLevel = SearchPerformanceLevel.PartlyReduced;

	[Persisted]
	internal bool ignoreSSLWarnings;

	[Persisted]
	internal string[] ruleSites = new string[0];

	[Persisted]
	internal int[] ruleHitRates = new int[0];

	[Persisted]
	private bool healthRuleRegistered;

	private static char[] invalidInternetIdentityChars = new char[1] { '"' };

	private SiteHitRulesCollection hitRules;

	private WebProxy proxy;

	private bool bInitialized;

	private object mtx = new object();

	/// <summary>Gets the display name that describes the service instance in the Administration user interface.</summary>
	public override string TypeName => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchService_TypeName_Text);

	public override string Description => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchService_Description_Text);

	/// <summary>Gets or sets a value that indicates whether an instance of the service must be running on at least one server in a farm.</summary>
	/// <returns>
	/// Returns <see cref="T:System.Boolean" />.
	/// </returns>
	public override bool Required => true;

	public override bool SystemService => false;

	/// <summary>An e-mail address that external site administrators can contact if problems arise when their site is being crawled.</summary>
	public string ContactEmail
	{
		get
		{
			return contactEmail;
		}
		set
		{
			if (value == null)
			{
				contactEmail = string.Empty;
			}
			else
			{
				contactEmail = value.Trim();
			}
		}
	}

	/// <summary>Gets or sets the amount of time (in seconds) that the search server will wait while connecting to other services.</summary>
	public int ConnectionTimeout
	{
		get
		{
			return connectionTimeout;
		}
		set
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange(value, "ConnectionTimeout", 0, int.MaxValue);
			connectionTimeout = value;
		}
	}

	/// <summary>Gets or sets the amount of time (in seconds) that the search server will wait for request acknowledgement while connecting to other services.</summary>
	public int AcknowledgementTimeout
	{
		get
		{
			return acknowledgementTimeout;
		}
		set
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange(value, "AcknowledgementTimeout", 0, int.MaxValue);
			acknowledgementTimeout = value;
		}
	}

	/// <summary>Specifies whether the search service uses a proxy server or connects directly when crawling content.</summary>
	public ProxyType ProxyType
	{
		get
		{
			return proxyType;
		}
		set
		{
			if (!Enum.IsDefined(typeof(ProxyType), value))
			{
				throw new InvalidEnumArgumentException("ProxyType", (int)value, typeof(ProxyType));
			}
			proxyType = value;
		}
	}

	/// <summary>Gets the <see cref="T:System.Net.WebProxy" /> object that contains the proxy server settings used when crawling other servers.</summary>
	public WebProxy WebProxy
	{
		get
		{
			if (proxy == null)
			{
				proxy = new WebProxy(proxyServer, proxyBypassLocal, proxyBypassAddresses);
				if (!string.IsNullOrEmpty(proxyUserName) && !string.IsNullOrEmpty(proxyPassword))
				{
					if (!string.IsNullOrEmpty(proxyDomain))
					{
						proxy.Credentials = new NetworkCredential(proxyUserName, proxyPassword, proxyDomain);
					}
					else
					{
						proxy.Credentials = new NetworkCredential(proxyUserName, proxyPassword);
					}
				}
			}
			return proxy;
		}
	}

	/// <summary>Gets or sets a value that determines whether the crawl proxy settings will be used for federated search.</summary>
	/// <returns>
	/// Returns <see cref="T:System.Boolean" />.
	/// </returns>
	public bool UseCrawlProxyForFederation
	{
		get
		{
			return UseCrawlProxyFederationInternal(useProxyForFederation);
		}
		set
		{
			useProxyForFederationInitialized = true;
			useProxyForFederation = value;
		}
	}

	/// <summary>A Boolean value that determines whether the search service will ignore Secure Sockets Layer (SSL) certificate name warnings.</summary>
	public bool IgnoreSSLWarnings
	{
		get
		{
			return ignoreSSLWarnings;
		}
		set
		{
			ignoreSSLWarnings = value;
		}
	}

	/// <summary>Gets or sets the value that the crawler sends in the headers of its HTTP requests to sites when it fetches their pages.</summary>
	public string InternetIdentity
	{
		get
		{
			return internetIdentity;
		}
		set
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(value, "InternetIdentity");
			Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange(value, "InternetIdentity", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.InternetIdentityInvalid), invalidInternetIdentityChars, 1, 255);
			internetIdentity = value;
		}
	}

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.Search.Administration.SearchPerformanceLevel" /> object associated with the search service.</summary>
	public SearchPerformanceLevel PerformanceLevel
	{
		get
		{
			return perfLevel;
		}
		set
		{
			Microsoft.Office.Server.Search.DataVerification.ThrowIfOutOfRange((int)value, "PerformanceLevel", 0, 2);
			perfLevel = value;
		}
	}

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.Search.Administration.SiteHitRulesCollection" />  object associated with the search service.</summary>
	public SiteHitRulesCollection SiteHitRules
	{
		get
		{
			ValidateState();
			return hitRules;
		}
	}

	public SPServiceApplicationCollection SearchApplications
	{
		get
		{
			SearchQueryAndSiteSettingsService searchQueryAndSiteSettingsService = EnsureSearchQueryAndSiteSettingsService(base.Farm);
			return searchQueryAndSiteSettingsService.Applications;
		}
	}

	public static SearchService Service => GetService(null);

	internal static SearchService Local => Service;

	internal static SearchQueryAndSiteSettingsService WebService => EnsureSearchQueryAndSiteSettingsService(SPFarm.Local);

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <returns>
	/// Returns <see cref="T:System.Boolean" />.
	/// </returns>
	bool IBackupRestore.CanSelectForBackup
	{
		get
		{
			return true;
		}
		set
		{
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <returns>
	/// Returns <see cref="T:System.UInt64" />.
	/// </returns>
	ulong IBackupRestore.DiskSizeRequired => 0uL;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <returns>
	/// Returns <see cref="T:System.Boolean" />.
	/// </returns>
	bool IBackupRestore.CanSelectForRestore
	{
		get
		{
			return true;
		}
		set
		{
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <returns>
	/// Returns <see cref="T:System.Boolean" />.
	/// </returns>
	bool IBackupRestore.CanRenameOnRestore => false;

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <returns>
	/// Returns <see cref="T:System.String" />.
	/// </returns>
	string IBackupRestore.Name
	{
		get
		{
			return Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchService_BR_Name_Text);
		}
		set
		{
		}
	}

	public IEnumerable<SearchServiceApplication> SearchServiceApplications => SearchApplications.OfType<SearchServiceApplication>();

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public SearchService()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="name"></param>
	/// <param name="farm"></param>
	public SearchService(string name, SPFarm farm)
		: base(name, farm)
	{
		if (name == null)
		{
			throw new ArgumentNullException("name");
		}
		if (!name.Equals("OSearch16", StringComparison.OrdinalIgnoreCase))
		{
			throw new ArgumentOutOfRangeException("name", name, string.Empty);
		}
		if (farm == null)
		{
			throw new ArgumentNullException("farm");
		}
		if (SPServer.LocalServerRole == SPServerRole.SingleServer)
		{
			ULS.SendTraceTag(7905436u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Unexpected usage of SPServerRole.SingleServer detected.  This server role is no longer supported.  Use SPServerRole.SingleServerFarm instead.");
			ContactEmail = "someone@example.com";
			PerformanceLevel = SearchPerformanceLevel.Reduced;
		}
		else
		{
			PerformanceLevel = SearchPerformanceLevel.Maximum;
		}
		useProxyForFederationInitialized = true;
	}

	internal bool UseCrawlProxyFederationInternal(bool DefaultValueIfUnintialized)
	{
		if (!useProxyForFederationInitialized)
		{
			return DefaultValueIfUnintialized;
		}
		return useProxyForFederation;
	}

	internal void ResetHealthRulesRegistration()
	{
		healthRuleRegistered = false;
		Update();
	}

	internal List<Microsoft.Office.Server.Search.Administration.VssData> GetVssData()
	{
		IPGlobalProperties iPGlobalProperties = IPGlobalProperties.GetIPGlobalProperties();
		string text = iPGlobalProperties.HostName + "." + iPGlobalProperties.DomainName;
		List<Microsoft.Office.Server.Search.Administration.VssData> list = new List<Microsoft.Office.Server.Search.Administration.VssData>();
		ULS.SendTraceTag(1413461u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Retrieving Index Paths in host : {0}", text);
		foreach (SPServiceApplication searchApplication in Service.SearchApplications)
		{
			SearchServiceApplication searchServiceApplication = searchApplication as SearchServiceApplication;
			if (searchServiceApplication == null || searchServiceApplication.Status != SPObjectStatus.Online)
			{
				continue;
			}
			try
			{
				SystemClient systemClient = searchServiceApplication.GetSystemClient();
				IIndexControllerManagementAgent managementAgentClient = systemClient.GetManagementAgentClient<IIndexControllerManagementAgent>(systemClient.NodeName, "IndexController");
				ULS.SendTraceTag(1413462u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Trying to get Index Paths");
				List<string> list2 = new List<string>();
				list2.AddRange(managementAgentClient.DiskLocations(text));
				if (list2.Count <= 0)
				{
					ULS.SendTraceTag(3470737u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Skipping adding IndexComponentGroup for SSA {0}, since no Index components are present in server {1}", searchServiceApplication.Name, text);
					continue;
				}
				List<string> indexPaths = list2.ConvertAll((string x) => x.Replace("/", "\\"));
				string groupComponentName = "IndexComponentGroup_" + searchServiceApplication.ApplicationName;
				Microsoft.Office.Server.Search.Administration.VssData item = new Microsoft.Office.Server.Search.Administration.VssData(groupComponentName, indexPaths);
				list.Add(item);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1413463u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Unable to retrieve Index Paths for Search Service Application - {0}: {1}", searchServiceApplication.Name, ex);
				list.Clear();
				return list;
			}
		}
		return list;
	}

	internal void TraceLogForVSS(string msg)
	{
		ULS.SendTraceTag(1413464u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "VSS - {0}", msg);
	}

	public SearchServiceApplication CreateApplication(string name, SPDatabaseParameters adminDBParameters, SPDatabaseParameters propertyStoreDBParameters, SPDatabaseParameters crawlStoreDBParameters, SPIisWebServiceApplicationPool applicationPool, SPIisWebServiceApplicationPool adminApplicationPool)
	{
		string text = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.CleanupDatabaseName(name);
		SPDatabaseParameters analyticsReportingStoreDBParameters = SPDatabaseParameters.CreateParameters(text + "_AnalyticsReportingStoreDB", SPDatabaseParameterOptions.GenerateUniqueName);
		SPDatabaseParameters linksStoreDBParameters = SPDatabaseParameters.CreateParameters(text + "_LinksStoreDB", SPDatabaseParameterOptions.GenerateUniqueName);
		return CreateApplication(name, adminDBParameters, propertyStoreDBParameters, crawlStoreDBParameters, analyticsReportingStoreDBParameters, linksStoreDBParameters, applicationPool, adminApplicationPool);
	}

	public SearchServiceApplication CreateApplication(string name, SPDatabaseParameters adminDBParameters, SPDatabaseParameters propertyStoreDBParameters, SPDatabaseParameters crawlStoreDBParameters, SPDatabaseParameters analyticsReportingStoreDBParameters, SPDatabaseParameters linksStoreDBParameters, SPIisWebServiceApplicationPool applicationPool, SPIisWebServiceApplicationPool adminApplicationPool)
	{
		string text = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.CleanupDatabaseName(name);
		Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters searchSettingsDBParameters = (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSpo() ? Microsoft.Office.Server.Search.SharepointIsolation.SearchDatabaseParameters.CreateUniqueNameDatabase(text + "_SearchSettingsStoreDB") : null);
		return CreateApplication(name, new Microsoft.Office.Server.Search.SharepointIsolation.SearchDatabaseParameters(adminDBParameters), searchSettingsDBParameters, new Microsoft.Office.Server.Search.SharepointIsolation.SearchDatabaseParameters[1]
		{
			new Microsoft.Office.Server.Search.SharepointIsolation.SearchDatabaseParameters(crawlStoreDBParameters)
		}, new Microsoft.Office.Server.Search.SharepointIsolation.SearchDatabaseParameters[1]
		{
			new Microsoft.Office.Server.Search.SharepointIsolation.SearchDatabaseParameters(analyticsReportingStoreDBParameters)
		}, new Microsoft.Office.Server.Search.SharepointIsolation.SearchDatabaseParameters[1]
		{
			new Microsoft.Office.Server.Search.SharepointIsolation.SearchDatabaseParameters(linksStoreDBParameters)
		}, applicationPool, adminApplicationPool, SPPartitionOptions.UnPartitioned, cloudIndex: false);
	}

	internal SearchServiceApplication CreateApplication(string name, Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters adminDBParameters, Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters searchSettingsDBParameters, IEnumerable<Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters> crawlStoreDBParameters, IEnumerable<Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters> analyticsReportingStoreDBParameters, IEnumerable<Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters> linksStoreDBParameters, SPIisWebServiceApplicationPool applicationPool, SPIisWebServiceApplicationPool adminApplicationPool, SPPartitionOptions partitionOptions, bool cloudIndex)
	{
		SearchQueryAndSiteSettingsService service = EnsureSearchQueryAndSiteSettingsService(base.Farm);
		VerifySearchServiceApplicationName(name);
		return SearchServiceApplication.Create(name, service, applicationPool, adminApplicationPool, adminDBParameters, searchSettingsDBParameters, crawlStoreDBParameters, analyticsReportingStoreDBParameters, linksStoreDBParameters, partitionOptions, cloudIndex);
	}

	public SearchServiceApplication RestoreApplication(string name, SearchTopologySettings topologySettings, SPIisWebServiceApplicationPool applicationPool, bool keepId)
	{
		return RestoreApplication(name, topologySettings, applicationPool, keepId, deferUpgradeActions: false);
	}

	public SearchServiceApplication RestoreApplication(string name, SearchTopologySettings topologySettings, SPIisWebServiceApplicationPool applicationPool, bool keepId, bool deferUpgradeActions)
	{
		SearchQueryAndSiteSettingsService service = EnsureSearchQueryAndSiteSettingsService(base.Farm);
		VerifySearchServiceApplicationName(name);
		SearchServiceApplication newApp = SearchServiceApplication.Restore(name, service, applicationPool, topologySettings, SPPartitionOptions.UnPartitioned, keepId, deferUpgradeActions);
		ULS.SendTraceTag(1684747113u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Provisioning search application '{0}'", name);
		SearchServiceApplication.UpdateIgnoreSPUpdatedConcurrencyException("SearchServiceApplication.RestoreApplication: call Provision() on restored service application", newApp.Provision, delegate
		{
			SPPersistedObject sPPersistedObject = newApp;
			SearchServiceApplication searchServiceApplication = sPPersistedObject.Clone() as SearchServiceApplication;
			searchServiceApplication.Provision();
		}, 3);
		ULS.SendTraceTag(1684747114u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Search application '{0}' provisioned", name);
		return newApp;
	}

	public SearchServiceApplication RestoreApplication(string name, SPDatabaseParameters adminDBParameters, SearchServiceInstance adminComponentInstance, SPIisWebServiceApplicationPool applicationPool)
	{
		SearchQueryAndSiteSettingsService service = EnsureSearchQueryAndSiteSettingsService(base.Farm);
		VerifySearchServiceApplicationName(name);
		SearchServiceApplication searchServiceApplication = SearchServiceApplication.Restore(name, service, applicationPool, adminDBParameters, adminComponentInstance);
		ULS.SendTraceTag(1684747115u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Provisioning search application '{0}'", name);
		searchServiceApplication.Provision();
		ULS.SendTraceTag(1684747116u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Search application '{0}' provisioned", name);
		return searchServiceApplication;
	}

	private void VerifySearchServiceApplicationName(string name)
	{
		if (string.IsNullOrEmpty(name))
		{
			throw new ArgumentNullException("name");
		}
		if (null != SearchApplications.GetValue<SearchServiceApplication>(name))
		{
			throw new ArgumentException(string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_DuplicateSearchApplicationName), name));
		}
	}

	public SearchServiceApplicationProxy CreateProxy(string name, SearchServiceApplication searchApp)
	{
		return CreateProxy(name, searchApp, SPPartitionOptions.UnPartitioned);
	}

	internal SearchServiceApplicationProxy CreateProxy(string name, SearchServiceApplication searchApp, SPPartitionOptions partitionOptions)
	{
		if (null == searchApp)
		{
			throw new ArgumentNullException("searchApp");
		}
		SearchQueryAndSiteSettingsServiceProxy searchQueryAndSiteSettingsServiceProxy = (SearchQueryAndSiteSettingsServiceProxy)base.Farm.GetObject(string.Empty, base.Farm.Id, typeof(SearchQueryAndSiteSettingsServiceProxy));
		if (null == searchQueryAndSiteSettingsServiceProxy)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_NoSearchWebServiceManagerServiceProxy));
		}
		SearchServiceApplicationProxy value = searchQueryAndSiteSettingsServiceProxy.ApplicationProxies.GetValue<SearchServiceApplicationProxy>(name);
		if (value != null)
		{
			return value;
		}
		return new SearchServiceApplicationProxy(name, searchQueryAndSiteSettingsServiceProxy, searchApp.Uri, partitionOptions);
	}

	/// <summary>Causes the search service to save its state and propagate changes to all the servers in the farm.</summary>
	public override void Update()
	{
		if (proxy != null)
		{
			proxyServer = proxy.Address;
			proxyBypassLocal = proxy.BypassProxyOnLocal;
			proxyBypassAddresses = proxy.BypassList;
			if (proxy.Credentials != null)
			{
				NetworkCredential networkCredential = (NetworkCredential)proxy.Credentials;
				proxyUserName = networkCredential.UserName;
				proxyPassword = networkCredential.Password;
				proxyDomain = networkCredential.Domain;
			}
		}
		base.Update();
	}

	/// <summary>Provisions a search service and sets the account of the search service to the global administration account.</summary>
	public override void Provision()
	{
		ULS.SendTraceTag(1684747120u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "SearchService.Provision: Begin.");
		try
		{
			base.Provision();
			if (string.IsNullOrEmpty(ContactEmail) || "someone@example.com".Equals(ContactEmail, StringComparison.OrdinalIgnoreCase))
			{
				SPAdministrationWebApplication local = SPAdministrationWebApplication.Local;
				if (null != local)
				{
					string outboundMailSenderAddress = local.OutboundMailSenderAddress;
					if (!string.IsNullOrEmpty(outboundMailSenderAddress) && !ContactEmail.Equals(outboundMailSenderAddress, StringComparison.OrdinalIgnoreCase))
					{
						ContactEmail = outboundMailSenderAddress;
						ULS.SendTraceTag(1684747121u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchService.Provision: Setting contact e-mail.");
						Update();
					}
				}
			}
			if (healthRuleRegistered)
			{
				return;
			}
			using SPHealthRulesList sPHealthRulesList = SPHealthRulesList.Local;
			if (sPHealthRulesList != null)
			{
				RegisterHealthRule(sPHealthRulesList, new Microsoft.Office.Server.Search.Administration.Health.CrawlStoresMayBeFragmented());
				healthRuleRegistered = true;
				Update();
			}
		}
		catch (SPUpdatedConcurrencyException ex)
		{
			ULS.SendTraceTag(1684747122u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchService.Provision: The service instance will call this method again again in its Synchronize method; ignoring. {0}", ex.ToString());
		}
		finally
		{
			ULS.SendTraceTag(1684747123u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "SearchService.Provision: End.");
		}
	}

	/// <summary>Turns off the service instance.</summary>
	public override void Unprovision()
	{
		base.Unprovision();
		ULS.SendTraceTag(1718891576u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unprovisioning TraceDiagnosticsProvider.");
		TraceDiagnosticsProvider.UnprovisionJob(this);
		if (base.Status != SPObjectStatus.Disabled)
		{
			base.Status = SPObjectStatus.Disabled;
		}
		Update();
	}

	/// <summary>Deletes the service instance.</summary>
	public override void Delete()
	{
		Unprovision();
		base.Delete();
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <returns>
	/// Returns <see cref="T:System.Boolean" />.
	/// </returns>
	/// <param name="sender"></param>
	/// <param name="info"></param>
	bool IBackupRestore.OnAbort(object sender, SPBackupRestoreInformation info)
	{
		return true;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <returns>
	/// Returns <see cref="T:System.Boolean" />.
	/// </returns>
	/// <param name="sender"></param>
	/// <param name="info"></param>
	bool IBackupRestore.OnPrepareBackup(object sender, SPBackupInformation info)
	{
		info.SetParameter("SPName", base.Name);
		return true;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <returns>
	/// Returns <see cref="T:System.Boolean" />.
	/// </returns>
	/// <param name="sender"></param>
	/// <param name="info"></param>
	bool IBackupRestore.OnBackup(object sender, SPBackupInformation info)
	{
		info.CurrentProgress = 50;
		return true;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <returns>
	/// Returns <see cref="T:System.Boolean" />.
	/// </returns>
	/// <param name="sender"></param>
	/// <param name="info"></param>
	bool IBackupRestore.OnBackupComplete(object sender, SPBackupInformation info)
	{
		info.CurrentProgress = 100;
		return true;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="parent"></param>
	void IBackupRestore.AddBackupObjects(SPBackupRestoreObject parent)
	{
		SPBackupRestoreObject sPBackupRestoreObject = parent.AddChild(this);
		sPBackupRestoreObject.Information.SetParameter("SPTypeName", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchService_BR_Type_Text));
		sPBackupRestoreObject.Information.SetParameter("SPDescription", Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchService_BR_Description_Text));
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <returns>
	/// Returns <see cref="T:System.Boolean" />.
	/// </returns>
	/// <param name="sender"></param>
	/// <param name="info"></param>
	bool IBackupRestore.OnPreRestore(object sender, SPRestoreInformation info)
	{
		return true;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <returns>
	/// Returns <see cref="T:System.Boolean" />.
	/// </returns>
	/// <param name="sender"></param>
	/// <param name="info"></param>
	bool IBackupRestore.OnRestore(object sender, SPRestoreInformation info)
	{
		SearchService service = GetService(null);
		if (null != service)
		{
			ULS.SendTraceTag(1684747124u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Restoring Search Service '{0}'", service.Name);
			SiteHitRulesCollection siteHitRules = service.SiteHitRules;
			if (siteHitRules != null)
			{
				ULS.SendTraceTag(1684747125u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Restoring site hit rules.");
				List<SiteHitRule> list = new List<SiteHitRule>();
				foreach (SiteHitRule item in siteHitRules)
				{
					list.Add(item);
				}
				foreach (SiteHitRule item2 in list)
				{
					siteHitRules.Remove(item2);
				}
				foreach (SiteHitRule siteHitRule in SiteHitRules)
				{
					siteHitRules.Create(siteHitRule.Site, siteHitRule.HitRate, siteHitRule.Behavior);
				}
			}
		}
		else
		{
			ULS.SendTraceTag(1684747126u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchService.OnRestore: Search service is not running on the farm; skip site hit rules restore.");
		}
		info.CurrentProgress = 50;
		return true;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <returns>
	/// Returns <see cref="T:System.Boolean" />.
	/// </returns>
	/// <param name="sender"></param>
	/// <param name="info"></param>
	bool IBackupRestore.OnPostRestore(object sender, SPRestoreInformation info)
	{
		if (info != null)
		{
			info.CurrentProgress = 100;
		}
		return true;
	}

	internal static SearchService GetService(SPFarm farm)
	{
		if (null == farm)
		{
			ULS.SendTraceTag(1684747127u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "SearchService.GetService: Getting the farm the server is joined to.");
			farm = SPFarm.Local;
			if (null == farm)
			{
				ULS.SendTraceTag(1684747128u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "This server is not joined to a farm.");
				return null;
			}
		}
		ULS.SendTraceTag(1684747129u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "SearchService.GetService: Getting the search service from the farm.");
		return farm.Services.GetValue<SearchService>("OSearch16");
	}

	internal SearchServiceApplicationProxy GetProxy(SearchServiceApplication searchApp)
	{
		if (null == searchApp)
		{
			throw new ArgumentNullException("searchApp");
		}
		SearchQueryAndSiteSettingsServiceProxy searchQueryAndSiteSettingsServiceProxy = (SearchQueryAndSiteSettingsServiceProxy)base.Farm.GetObject(string.Empty, base.Farm.Id, typeof(SearchQueryAndSiteSettingsServiceProxy));
		if (null == searchQueryAndSiteSettingsServiceProxy)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_NoSearchWebServiceManagerServiceProxy));
		}
		return searchQueryAndSiteSettingsServiceProxy.ApplicationProxies.OfType<SearchServiceApplicationProxy>().FirstOrDefault((SearchServiceApplicationProxy x) => x.ServiceEndpointUri == searchApp.Uri);
	}

	public override void UpdateCredentials(string formerUsername)
	{
		SearchQueryAndSiteSettingsService value = base.Farm.Services.GetValue<SearchQueryAndSiteSettingsService>(string.Empty);
		if (value == null)
		{
			ULS.SendTraceTag(1715042421u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "SearchService.UpdateCredentials: SearchQuerAndSiteSettingsService not found.");
			return;
		}
		foreach (SPServiceApplication application in value.Applications)
		{
			SearchServiceApplication searchServiceApplication = application as SearchServiceApplication;
			if (!(searchServiceApplication == null))
			{
				searchServiceApplication.SynchronizeDatabases();
			}
		}
	}

	private void ValidateState()
	{
		if (bInitialized)
		{
			return;
		}
		lock (mtx)
		{
			if (!bInitialized)
			{
				hitRules = new SiteHitRulesCollection(this);
				bInitialized = true;
			}
		}
	}

	private static SearchQueryAndSiteSettingsService EnsureSearchQueryAndSiteSettingsService(SPFarm farm)
	{
		SearchQueryAndSiteSettingsService searchQueryAndSiteSettingsService = (SearchQueryAndSiteSettingsService)farm.GetObject(string.Empty, farm.Id, typeof(SearchQueryAndSiteSettingsService));
		if (searchQueryAndSiteSettingsService == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_NoSearchWebServiceManagerService));
		}
		return searchQueryAndSiteSettingsService;
	}

	private static SearchQueryAndSiteSettingsServiceProxy EnsureSearchQueryAndSiteSettingsServiceProxy(SPFarm farm)
	{
		SearchQueryAndSiteSettingsServiceProxy searchQueryAndSiteSettingsServiceProxy = (SearchQueryAndSiteSettingsServiceProxy)farm.GetObject(string.Empty, farm.Id, typeof(SearchQueryAndSiteSettingsServiceProxy));
		if (searchQueryAndSiteSettingsServiceProxy == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_NoSearchWebServiceManagerServiceProxy));
		}
		return searchQueryAndSiteSettingsServiceProxy;
	}

	private void RegisterHealthRule(SPHealthRulesList rulesList, SPHealthAnalysisRule rule)
	{
		if (rulesList == null)
		{
			throw new ArgumentNullException("rulesList");
		}
		rulesList.AddItem(rule, overwrite: true);
	}

	internal SearchServiceApplication CreateApplicationWithDefaultTopology(string name, bool cloudIndex, SPIisWebServiceApplicationPool applicationPool, SPIisWebServiceApplicationPool searchAdminApplicationPool)
	{
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(name))
		{
			throw new ArgumentNullException("name");
		}
		if (applicationPool == null)
		{
			throw new ArgumentNullException("applicationPool");
		}
		if (searchAdminApplicationPool == null)
		{
			throw new ArgumentNullException("searchAdminApplicationPool");
		}
		SearchServiceApplication searchServiceApplication = SearchApplications.GetValue<SearchServiceApplication>(name);
		if (searchServiceApplication == null)
		{
			SearchServiceInstance searchServiceInstance = SearchServiceInstance.Local;
			if (searchServiceInstance == null)
			{
				searchServiceInstance = Service.Instances.OfType<SearchServiceInstance>().FirstOrDefault();
				if (searchServiceInstance == null)
				{
					throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NoSearchServiceInstances));
				}
			}
			if (searchServiceInstance.Status != SPObjectStatus.Online)
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.EnsureServiceInstanceOnline(searchServiceInstance);
				searchServiceInstance = (SearchServiceInstance)searchServiceInstance.Clone();
			}
			VerifySearchServiceApplicationName(name);
			string text = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.CleanupDatabaseName(name);
			Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters adminDBParameters = Microsoft.Office.Server.Search.SharepointIsolation.SearchDatabaseParameters.CreateUniqueNameDatabase(text + "_DB");
			Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters searchDatabaseParameters = Microsoft.Office.Server.Search.SharepointIsolation.SearchDatabaseParameters.CreateUniqueNameDatabase(text + "_CrawlStoreDB");
			Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters searchDatabaseParameters2 = Microsoft.Office.Server.Search.SharepointIsolation.SearchDatabaseParameters.CreateUniqueNameDatabase(text + "_AnalyticsReportingStoreDB");
			Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters searchDatabaseParameters3 = Microsoft.Office.Server.Search.SharepointIsolation.SearchDatabaseParameters.CreateUniqueNameDatabase(text + "_LinksStoreDB");
			Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters searchSettingsDBParameters = (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSpo() ? Microsoft.Office.Server.Search.SharepointIsolation.SearchDatabaseParameters.CreateUniqueNameDatabase(text + "_SearchSettingsStoreDB") : null);
			searchServiceApplication = CreateApplication(name, adminDBParameters, searchSettingsDBParameters, new Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters[1] { searchDatabaseParameters }, new Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters[1] { searchDatabaseParameters2 }, new Microsoft.Office.Server.Search.SharepointIsolation.ISearchDatabaseParameters[1] { searchDatabaseParameters3 }, applicationPool, searchAdminApplicationPool, SPPartitionOptions.UnPartitioned, cloudIndex);
			ULS.SendTraceTag(1717645415u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "OOB people crawl needs to be set up for search application '{0}'", name);
			searchServiceApplication.ShouldSetupOOBPeopleCrawl = true;
			searchServiceApplication.Update();
			ULS.SendTraceTag(1684747130u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Search application '{0}' created", name);
			searchServiceApplication.InitDefaultTopology(searchServiceInstance);
		}
		return searchServiceApplication;
	}
}
