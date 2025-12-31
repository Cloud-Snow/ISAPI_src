using System;
using System.Collections;
using System.Collections.Specialized;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Search.Administration.MSSITLB;

namespace Microsoft.SharePoint.Search.Administration;

internal sealed class SPPrimaryGathererProject : PrimaryGathererProject
{
	private static readonly string DefaultContentSourceName = "Default";

	private static readonly string DefaultAdminContentSourceName = "Administration";

	private static readonly string WSSInternalProtocol = "sts4";

	internal SPPrimaryGathererProject(GathererApplication objGathererApplication)
		: base("Search", objGathererApplication)
	{
	}

	internal override void Provision()
	{
		base.Provision();
		ProvisionContentSources();
	}

	protected override void ProvisionActivePlugins()
	{
		base.ProvisionActivePlugins();
	}

	internal override void ProvisionContentSources()
	{
		ProvisionAdminContentSource();
		SPWebService contentService = SPWebService.ContentService;
		if (contentService == null)
		{
			return;
		}
		SPSearchService service = SPSearchService.GetService(base.GathererApplication.SearchApplication.Farm);
		string text = service.CrawlAccount;
		if (string.IsNullOrEmpty(text))
		{
			text = service.ProcessIdentity.Username;
		}
		SPWebApplicationCollection sPWebApplicationCollection = new SPWebApplicationCollection(contentService);
		if (SPServer.LocalServerRole == SPServerRole.SingleServer && string.IsNullOrEmpty(SearchAdminUtils.SearchProviderName))
		{
			ULS.SendTraceTag(7905472u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Unexpected usage of SPServerRole.SingleServer detected.  This server role is no longer supported.  Use SPServerRole.SingleServerFarm instead.");
			SPServiceInstance value = SPServer.Local.ServiceInstances.GetValue<SPSearchServiceInstance>();
			if (null != value)
			{
				foreach (SPWebApplication item in sPWebApplicationCollection)
				{
					if (item.Status != SPObjectStatus.Online)
					{
						continue;
					}
					if (item.Properties.Contains("Microsoft.SharePoint.Search.NoIndex"))
					{
						object obj = item.Properties["Microsoft.SharePoint.Search.NoIndex"];
						if (obj != null && obj is int && (int)obj != 0)
						{
							continue;
						}
					}
					foreach (SPContentDatabase contentDatabase in item.ContentDatabases)
					{
						if (SPContentDatabaseLockManager.CanProcessContentDatabase(contentDatabase) && contentDatabase.SearchServiceInstance == null)
						{
							contentDatabase.SearchServiceInstance = value;
							try
							{
								contentDatabase.Update();
							}
							catch (Exception ex)
							{
								ULS.SendTraceTag(1684812645u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SPSearchServiceInstance::ProvisionContentSources failed with an exception. {0}", ex.ToString());
							}
						}
					}
				}
			}
		}
		IContentSource contentSource = ProvisionContentSource(DefaultContentSourceName, boolFollowDirectories: true, 1);
		string text2 = null;
		Uri uri = null;
		IDictionary dictionary = new HybridDictionary(caseInsensitive: true);
		IDictionary startAddresses = GetStartAddresses(contentSource);
		foreach (SPWebApplication item2 in sPWebApplicationCollection)
		{
			if (item2.Status != SPObjectStatus.Online)
			{
				continue;
			}
			if (item2.Properties.Contains("Microsoft.SharePoint.Search.NoIndex"))
			{
				object obj2 = item2.Properties["Microsoft.SharePoint.Search.NoIndex"];
				if (obj2 != null && obj2 is int && (int)obj2 != 0)
				{
					continue;
				}
			}
			uri = PrimaryGathererProject.GetWebApplicationStartAddress(item2);
			if (uri == null)
			{
				continue;
			}
			foreach (SPContentDatabase contentDatabase2 in item2.ContentDatabases)
			{
				if (contentDatabase2.SearchServiceInstance == null)
				{
					ULS.SendTraceTag(1684812646u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SPSearchServiceInstance::ProvisionContentSources - An SPSearchServiceInstance is not assigned to content database '{0}'.", contentDatabase2.Id);
				}
				else if (!(base.GathererApplication.SearchApplication.SearchServiceInstance == null) && !(contentDatabase2.SearchServiceInstance.Id != base.GathererApplication.SearchApplication.SearchServiceInstance.Id) && PrimaryGathererProject.GetWebApplicationStatus(item2) == SPObjectStatus.Online)
				{
					SearchAdminUtils.EnsureFullReadAccess(item2, text);
					text2 = GetUrl(uri, contentDatabase2);
					if (dictionary[text2] == null)
					{
						dictionary.Add(text2, true);
						startAddresses.Remove(text2);
						ProvisionStartAddress(contentSource, text2, uri.Authority);
					}
				}
			}
		}
		if (contentSource.Status != 0)
		{
			ULS.SendTraceTag(1684812647u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "WSS Search: Skipping start address cleanup phase because the default content source is not idle (status = {0}).", SearchAdminUtils.GetGathererStatusString(contentSource.Status));
		}
		else
		{
			foreach (string key in startAddresses.Keys)
			{
				UnprovisionStartAdddress(contentSource, key);
			}
		}
		uint count = (uint)GetStartAddresses(contentSource).Count;
		if (base.GathererApplication.SearchServiceInstance.NonAdminStartAddressCount == count)
		{
			return;
		}
		base.GathererApplication.SearchServiceInstance.NonAdminStartAddressCount = count;
		try
		{
			base.GathererApplication.SearchServiceInstance.Update();
		}
		catch (SPUpdatedConcurrencyException ex2)
		{
			ULS.SendTraceTag(1684812648u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "WSS Search: *ignore* the update concurrency failure to update the NonAdminStartAddressCount property b/c it will be retried soon. {0}.", ex2.ToString());
		}
	}

	private void ProvisionAdminContentSource()
	{
		SPAdministrationWebApplication local = SPAdministrationWebApplication.Local;
		if (local == null)
		{
			return;
		}
		bool flag = false;
		if (local.Status == SPObjectStatus.Online)
		{
			if (local.Properties.Contains("Microsoft.SharePoint.Search.NoIndex"))
			{
				object obj = local.Properties["Microsoft.SharePoint.Search.NoIndex"];
				if (obj != null && obj is int && (int)obj != 0)
				{
					flag = true;
				}
			}
			if (!flag)
			{
				SPServiceInstance value = SPServer.Local.ServiceInstances.GetValue<SPSearchServiceInstance>();
				if (null != value)
				{
					foreach (SPContentDatabase contentDatabase in local.ContentDatabases)
					{
						if (SPContentDatabaseLockManager.CanProcessContentDatabase(contentDatabase) && contentDatabase.SearchServiceInstance == null)
						{
							contentDatabase.SearchServiceInstance = value;
							try
							{
								contentDatabase.Update();
							}
							catch (Exception ex)
							{
								ULS.SendTraceTag(1684812649u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "*ignore* SPSearchServiceInstance::ProvisionAdminContentSource failure to update content database. {0}", ex.ToString());
							}
						}
					}
				}
			}
		}
		IContentSource contentSource = ProvisionContentSource(DefaultAdminContentSourceName, boolFollowDirectories: true, 1);
		string text = null;
		Uri uri = null;
		IDictionary dictionary = new HybridDictionary(caseInsensitive: true);
		if (local.Status == SPObjectStatus.Online && !flag)
		{
			SPSearchService sPSearchService = base.GathererApplication.SearchApplication.SearchServiceInstance.Service as SPSearchService;
			string text2 = sPSearchService.CrawlAccount;
			if (string.IsNullOrEmpty(text2))
			{
				text2 = sPSearchService.ProcessIdentity.Username;
			}
			foreach (SPContentDatabase contentDatabase2 in local.ContentDatabases)
			{
				if (contentDatabase2.SearchServiceInstance == null)
				{
					ULS.SendTraceTag(1684812650u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SPSearchServiceInstance::ProvisionContentSources - An SPSearchServiceInstance is not assigned to content database '{0}'.", contentDatabase2.Id);
				}
				else if (!(base.GathererApplication.SearchApplication.SearchServiceInstance == null) && !(contentDatabase2.SearchServiceInstance.Id != base.GathererApplication.SearchApplication.SearchServiceInstance.Id) && PrimaryGathererProject.GetWebApplicationStatus(local) == SPObjectStatus.Online)
				{
					SearchAdminUtils.EnsureFullReadAccess(local, text2);
					uri = local.GetResponseUri(SPUrlZone.Default);
					text = GetUrl(uri, contentDatabase2);
					if (dictionary[text] == null)
					{
						dictionary.Add(text, true);
						ProvisionStartAddress(contentSource, text, uri.Authority);
					}
				}
			}
		}
		if (contentSource.Status != 0)
		{
			ULS.SendTraceTag(1684812651u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "WSS Search: Skipping start address cleanup phase because the admin content source is not idle (status = {0}).", SearchAdminUtils.GetGathererStatusString(contentSource.Status));
		}
	}

	private string GetProtocol(string scheme)
	{
		string text = WSSInternalProtocol;
		if (scheme.Equals(Uri.UriSchemeHttps, StringComparison.OrdinalIgnoreCase))
		{
			text += "s";
		}
		return text;
	}

	private string GetUrl(Uri siteUri, SPContentDatabase contentDatabase)
	{
		return string.Format("{0}{1}{2}/contentdbid={3}", GetProtocol(siteUri.Scheme), Uri.SchemeDelimiter, siteUri.Authority, contentDatabase.Id.ToString("B"));
	}
}
