using System;
using System.Collections;
using System.Collections.Specialized;
using System.Net;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration.MSSITLB;
using Microsoft.Search.Administration.Security;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Administration;

internal class Gatherer : Microsoft.Search.Administration.Security.Resources
{
	[Flags]
	internal enum PermissionsFlags
	{
		permQuery = 1,
		permWrite = 2,
		permControl = 4,
		permFullControl = 7
	}

	private SearchServiceApplication m_SearchApplication;

	private SearchServiceInstance m_searchServiceInstance;

	private IGatherManagerAdmin3 m_AdminObject;

	private IGatherApplications2 m_ApplicationsObject;

	private bool m_IsDirty;

	private string serverName;

	private string name;

	internal bool IsDirty
	{
		get
		{
			return m_IsDirty;
		}
		set
		{
			m_IsDirty = value;
		}
	}

	internal string Name
	{
		get
		{
			if (name == null)
			{
				name = MakeName();
			}
			return name;
		}
	}

	internal SearchServiceInstance SearchServiceInstance => m_searchServiceInstance;

	protected string ServerName
	{
		get
		{
			if (string.IsNullOrEmpty(serverName))
			{
				serverName = SearchServiceInstance.Server.Name;
			}
			return serverName;
		}
	}

	internal IGatherManagerAdmin3 AdminObject
	{
		get
		{
			if (m_AdminObject != null)
			{
				EnsureComServer();
			}
			if (m_AdminObject == null)
			{
				m_AdminObject = (IGatherManagerAdmin3)new CGatheringManagerClass();
			}
			return m_AdminObject;
		}
	}

	internal IGatherApplications2 ApplicationsObject
	{
		get
		{
			EnsureComServer();
			if (m_ApplicationsObject == null && m_AdminObject != null)
			{
				m_ApplicationsObject = (IGatherApplications2)AdminObject.GatherApplications;
			}
			return m_ApplicationsObject;
		}
	}

	internal SearchServiceApplication SearchApplication
	{
		get
		{
			return m_SearchApplication;
		}
		set
		{
			m_SearchApplication = value;
		}
	}

	internal string GathererPluginProgId => "OSearch16.Gatherer.1";

	internal string PluginManagerProgId => "OSearch16.Indexer.1";

	internal string ScopesPluginProgId => "OSearch16.ScopesPlugin.1";

	internal string FeatureExtractorPluginProgId => "OSearch16.FeatureExtractorPlugin.1";

	internal string ContentPluginProgId => "OSearch16.ContentPI.1";

	internal string AzurePluginProgId => "OSearch16.AzurePI.1";

	internal Gatherer()
	{
	}

	protected Gatherer(string name)
	{
		this.name = name;
	}

	internal Gatherer(SearchServiceInstance searchServiceInstance, SearchServiceApplication searchApplication, string stringUserProcessGroup, string stringAdminProcessGroup)
		: base(stringUserProcessGroup, stringAdminProcessGroup)
	{
		m_searchServiceInstance = searchServiceInstance;
		SearchApplication = searchApplication;
		name = null;
	}

	internal override bool Provision()
	{
		ResetCOMReferences();
		ProvisionGlobalProperties();
		ProvisionAccessList();
		ResetCOMReferences();
		return true;
	}

	internal override void Unprovision()
	{
		ResetCOMReferences();
	}

	internal virtual void ResetCOMReferences()
	{
		m_ApplicationsObject = null;
		m_AdminObject = null;
	}

	protected void EnsureComServer()
	{
		try
		{
			if (m_AdminObject == null)
			{
				_ = AdminObject.ConnectTimeout;
			}
			else
			{
				_ = m_AdminObject.ConnectTimeout;
			}
		}
		catch (COMException ex)
		{
			ULS.SendTraceTag(4071833u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Refreshing local DCOM interfaces in Gatherer::EnsureComServer. Exception ErrorCode: {0}; refreshing search admin COM interfaces. {1}", ex.ErrorCode, ex.ToString());
			ResetCOMReferences();
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(4071834u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unexpected exception caught in Gatherer::EnsureComServer. {0}", ex2.ToString());
			ResetCOMReferences();
			throw;
		}
	}

	internal IDictionary GetApplications()
	{
		IDictionary dictionary = new HybridDictionary(caseInsensitive: true);
		if (ApplicationsObject == null)
		{
			return dictionary;
		}
		foreach (IGatherApplication2 item in ApplicationsObject)
		{
			dictionary.Add(item.Name, true);
		}
		return dictionary;
	}

	internal void ProvisionGlobalProperties()
	{
		SearchService searchService = SearchServiceInstance.Service as SearchService;
		short num = (short)((short)searchService.PerformanceLevel * 2 + 1);
		if (num > 5)
		{
			num = 5;
		}
		string internetIdentity = searchService.InternetIdentity;
		string[] ruleSites = searchService.ruleSites;
		int[] ruleHitRates = searchService.ruleHitRates;
		bool ignoreSSLWarnings = searchService.IgnoreSSLWarnings;
		ProxyType proxyType = searchService.ProxyType;
		Uri address = searchService.WebProxy.Address;
		bool bypassProxyOnLocal = searchService.WebProxy.BypassProxyOnLocal;
		string[] bypassList = searchService.WebProxy.BypassList;
		string text = string.Empty;
		string bstrPassword = string.Empty;
		if (searchService.WebProxy.Credentials != null)
		{
			NetworkCredential networkCredential = (NetworkCredential)searchService.WebProxy.Credentials;
			text = networkCredential.UserName;
			bstrPassword = networkCredential.Password;
			string domain = networkCredential.Domain;
			if (!string.IsNullOrEmpty(domain))
			{
				text = domain + '\\' + text;
			}
		}
		string bstrDefaultCrawlTarget = (searchService.Properties["DefaultCrawlTarget"] as string) ?? string.Empty;
		bool vfUseSslWithDct = (searchService.Properties["UseSslWithDct"] as bool?) ?? true;
		bool vfUseDctForIntranet = (searchService.Properties["UseDctForIntranet"] as bool?) ?? false;
		string contactEmail = searchService.ContactEmail;
		int num2 = (int)searchService.Version;
		int configurationVersion = AdminObject.ConfigurationVersion;
		if (num2 != configurationVersion)
		{
			ULS.SendTraceTag(4071835u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Updating NT Search Service global settings: Old version={0}; New version={1}", configurationVersion, num2);
			if (contactEmail != null && contactEmail.Trim().Length > 0 && string.Compare(AdminObject.From, contactEmail, StringComparison.InvariantCultureIgnoreCase) != 0)
			{
				AdminObject.From = contactEmail;
				IsDirty = true;
			}
			AdminObject.UserAgent = internetIdentity;
			AdminObject.PerformanceLevel = num;
			AdminObject.IgnoreCertCNError = ignoreSSLWarnings;
			if (proxyType == ProxyType.Direct)
			{
				AdminObject.SetProxy(1, lLocalByPassProxy: false, 0, null, null, string.Empty, string.Empty);
			}
			else if (address == null || proxyType == ProxyType.Default)
			{
				AdminObject.SetProxy(0, lLocalByPassProxy: false, 0, null, null, string.Empty, string.Empty);
			}
			else
			{
				AdminObject.SetProxy(2, bypassProxyOnLocal, 0, address.AbsoluteUri.TrimEnd('/'), string.Join(";", bypassList), text, bstrPassword);
			}
			AdminObject.Servers.RemoveAll();
			for (int i = 0; i < ruleSites.Length; i++)
			{
				IGatherSiteHit gatherSiteHit = AdminObject.Servers.Add(ruleSites[i]);
				gatherSiteHit.HitInterval = ruleHitRates[i];
			}
			AdminObject.ConnectTimeout = searchService.ConnectionTimeout;
			AdminObject.DataTimeout = searchService.AcknowledgementTimeout;
			AdminObject.SetDefaultCrawlTarget(bstrDefaultCrawlTarget, vfUseSslWithDct, vfUseDctForIntranet);
			AdminObject.ConfigurationVersion = num2;
		}
		if (SearchServiceInstance.lastFarmAdminCredentialsVersion != SPFarm.Local.TimerService.ProcessIdentity.Version)
		{
			ProvisionAccessList();
			SearchServiceInstance.lastFarmAdminCredentialsVersion = SPFarm.Local.TimerService.ProcessIdentity.Version;
			try
			{
				SearchServiceInstance.Update();
			}
			catch (SPUpdatedConcurrencyException ex)
			{
				ULS.SendTraceTag(4071839u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "*ignore* the update concurrency failure to update the lastFarmAdminCredentialsVersion property b/c it will be retried soon. {0}.", ex.ToString());
			}
		}
	}

	protected virtual void ProvisionAccessList()
	{
		GrantSearchServiceAccess(new string[3]
		{
			base.UserProcessGroup.Value,
			base.AdminProcessGroup.Value,
			SPFarm.Local.TimerService.ProcessIdentity.Username
		});
	}

	internal void GrantSearchServiceAccess(string[] accounts)
	{
		Array array = Array.CreateInstance(typeof(object), accounts.Length, 2);
		for (int i = 0; i < accounts.Length; i++)
		{
			array.SetValue(accounts[i], i, 0);
			array.SetValue(PermissionsFlags.permFullControl, i, 1);
		}
		object pAccessListVar = array;
		ISearchAccessList accessList = AdminObject.AccessList;
		accessList.SetAccessList(ref pAccessListVar, fApplyToSubtree: false);
	}

	protected virtual string MakeName()
	{
		if (SearchApplication != null)
		{
			return SearchApplication.ApplicationName;
		}
		return string.Empty;
	}
}
