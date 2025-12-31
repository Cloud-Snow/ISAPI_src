using System;
using System.Collections;
using System.Collections.Specialized;
using System.Runtime.InteropServices;
using Microsoft.Search.Administration.Security;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Search.Administration.MSSITLB;

namespace Microsoft.SharePoint.Search.Administration;

internal class Gatherer : Resources
{
	[Flags]
	internal enum PermissionsFlags
	{
		permQuery = 1,
		permWrite = 2,
		permControl = 4,
		permFullControl = 7
	}

	private SPSearchServiceInstance m_SearchApplication;

	private SPSearchServiceInstance m_searchServiceInstance;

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

	internal SPSearchServiceInstance SearchServiceInstance => m_searchServiceInstance;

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

	internal SPSearchServiceInstance SearchApplication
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

	internal string GathererPluginProgId => "SPSearch4.Gatherer.1";

	internal string PluginManagerProgId => "SPSearch4.Indexer.1";

	internal string ScopesPluginProgId => "SPSearch4.ScopesPlugin.1";

	internal string FeatureExtractorPluginProgId => "SPSearch4.FeatureExtractorPlugin.1";

	internal Gatherer()
	{
	}

	protected Gatherer(string name)
	{
		this.name = name;
	}

	internal Gatherer(SPSearchServiceInstance searchServiceInstance, SPSearchServiceInstance searchApplication, string stringUserProcessGroup, string stringAdminProcessGroup)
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
		SPSearchService sPSearchService = SearchServiceInstance.Service as SPSearchService;
		short num = (short)((short)sPSearchService.PerformanceLevel * 2 + 1);
		if (num > 5)
		{
			num = 5;
		}
		string userAgent = "Mozilla/4.0 (compatible; MSIE 4.01; Windows NT; MS Search 6.0 Robot)";
		string[] array = new string[0];
		int[] array2 = new int[0];
		bool ignoreCertCNError = true;
		ProxyType proxyType = SearchServiceInstance.ProxyType;
		Uri address = SearchServiceInstance.WebProxy.Address;
		bool bypassProxyOnLocal = SearchServiceInstance.WebProxy.BypassProxyOnLocal;
		string[] bypassList = SearchServiceInstance.WebProxy.BypassList;
		string empty = string.Empty;
		string empty2 = string.Empty;
		string contactEmail = sPSearchService.ContactEmail;
		int num2 = (int)sPSearchService.Version;
		int configurationVersion = AdminObject.ConfigurationVersion;
		if (num2 != configurationVersion)
		{
			ULS.SendTraceTag(4071835u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Updating NT Search Service global settings: Old version={0}; New version={1}", configurationVersion, num2);
			if (contactEmail != null && contactEmail.Trim().Length > 0 && string.Compare(AdminObject.From, contactEmail, StringComparison.InvariantCultureIgnoreCase) != 0)
			{
				AdminObject.From = contactEmail;
				IsDirty = true;
			}
			AdminObject.UserAgent = userAgent;
			AdminObject.PerformanceLevel = num;
			AdminObject.IgnoreCertCNError = ignoreCertCNError;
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
				AdminObject.SetProxy(2, bypassProxyOnLocal, 0, address.AbsoluteUri.TrimEnd('/'), string.Join(";", bypassList), empty, empty2);
			}
			AdminObject.Servers.RemoveAll();
			for (int i = 0; i < array.Length; i++)
			{
				IGatherSiteHit gatherSiteHit = AdminObject.Servers.Add(array[i]);
				gatherSiteHit.HitInterval = array2[i];
			}
			if (sPSearchService.CrawlAccount != null && !string.IsNullOrEmpty(SearchAdminUtils.SecureStringToString(sPSearchService.CrawlPassword)))
			{
				string crawlAccount = sPSearchService.CrawlAccount;
				string bstrPassword = SearchAdminUtils.SecureStringToString(sPSearchService.CrawlPassword);
				ULS.SendTraceTag(4071836u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Setting the gatherer's default content access account to '{0}'.", crawlAccount);
				AdminObject.SetDefaultAccount(crawlAccount, bstrPassword);
			}
			else
			{
				string defaultAccountName = AdminObject.DefaultAccountName;
				ULS.SendTraceTag(4071837u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "The gatherer global default content access account is '{0}'.", defaultAccountName);
				if (defaultAccountName != null && defaultAccountName.Trim().Length > 0)
				{
					ULS.SendTraceTag(4071838u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Clearing the gatherer's obsolete default content access account '{0}' b/c a builtin account can't be impersonated. The service account will be used for indexing.", defaultAccountName);
					AdminObject.SetDefaultAccount(string.Empty, string.Empty);
				}
			}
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
