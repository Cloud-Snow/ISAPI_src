using System;
using System.Collections;
using System.Collections.Specialized;
using System.Security.Principal;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration.MSSITLB;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.AccessControl;

namespace Microsoft.Office.Server.Search.Administration;

internal sealed class OSSPrimaryGathererProject : Microsoft.Office.Server.Search.Administration.PrimaryGathererProject
{
	internal const string PeopleStartAddressPrefixV3 = "sps3";

	internal const string PeopleStartAddressPrefixV4 = "sps4";

	internal const string StartAddressCreatedProperty = "Microsoft.Office.Server.Search.StartAddressAutomaticallyCreated.";

	internal const string PeopleStartAddressCreatedProperty = "Microsoft.Office.Server.Search.PeopleStartAddressAutomaticallyCreated";

	internal const string ChildFarmStartAddressCreatedPropertyNamePrefix = "Microsoft.Office.Server.Search.ChildFarmStartAddressAutomaticallyCreated";

	internal OSSPrimaryGathererProject(Microsoft.Office.Server.Search.Administration.GathererApplication objGathererApplication, bool isIndex)
		: base("Portal_Content", objGathererApplication, isIndex)
	{
	}

	protected override void ProvisionActivePlugins()
	{
		if (base.IsIndex)
		{
			base.ProvisionActivePlugins();
		}
	}

	private void ProvisionAuthorityPage(Uri authorityPage)
	{
		Ranking ranking = new Ranking(base.GathererApplication.SearchApplication, RankingFilter.Administration, new SearchObjectOwner(Guid.Empty, Guid.Empty, Guid.Empty, Guid.Empty));
		ranking.AuthorityPages.Create(authorityPage, 0f);
	}

	private bool AuthorityPageDefined()
	{
		Ranking ranking = new Ranking(base.GathererApplication.SearchApplication, RankingFilter.Administration, new SearchObjectOwner(Guid.Empty, Guid.Empty, Guid.Empty, Guid.Empty));
		if (ranking.AuthorityPages.Count > 0)
		{
			return true;
		}
		return false;
	}

	private static string GetPeopleCrawlStartAddress(SPWebApplication wssWebApplication, SearchServiceApplication searchApplication, UserProfileApplication profileApplication)
	{
		if (wssWebApplication != null && searchApplication != null && profileApplication != null)
		{
			bool flag = false;
			bool flag2 = false;
			ULS.SendTraceTag(1717645416u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Fetching application URL...");
			Uri webApplicationStartAddress = Microsoft.Office.Server.Search.Administration.PrimaryGathererProject.GetWebApplicationStartAddress(wssWebApplication);
			if (webApplicationStartAddress == null)
			{
				ULS.SendTraceTag(1717645417u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "No appropriate application URL found.");
				return null;
			}
			ULS.SendTraceTag(1717645418u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Found application URL '{0}'.", webApplicationStartAddress);
			SPServiceApplicationProxyGroup serviceApplicationProxyGroup = wssWebApplication.ServiceApplicationProxyGroup;
			if (serviceApplicationProxyGroup != null && serviceApplicationProxyGroup.Proxies != null)
			{
				foreach (SPServiceApplicationProxy proxy in serviceApplicationProxyGroup.Proxies)
				{
					if (!(proxy != null))
					{
						continue;
					}
					SearchServiceApplicationProxy searchServiceApplicationProxy = proxy as SearchServiceApplicationProxy;
					if (searchServiceApplicationProxy != null && searchApplication.IsConnected(searchServiceApplicationProxy))
					{
						flag = true;
						continue;
					}
					UserProfileApplicationProxy userProfileApplicationProxy = proxy as UserProfileApplicationProxy;
					if (userProfileApplicationProxy != null && profileApplication.IsConnected(userProfileApplicationProxy))
					{
						flag2 = true;
					}
				}
				if (!flag)
				{
					ULS.SendTraceTag(1717645419u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Application does not consume expected search service.");
					return null;
				}
				if (!flag2)
				{
					ULS.SendTraceTag(1717645420u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Application does not consume expected profile service.");
					return null;
				}
				ULS.SendTraceTag(1717645421u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Application consumes both search and profile services.");
				string text = null;
				string scheme = webApplicationStartAddress.Scheme;
				if (string.Compare(scheme, "http", StringComparison.OrdinalIgnoreCase) == 0)
				{
					text = "sps3";
				}
				else
				{
					if (string.Compare(scheme, "https", StringComparison.OrdinalIgnoreCase) != 0)
					{
						ULS.SendTraceTag(1717645422u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Unexpected url scheme in url '{0}'", webApplicationStartAddress);
						return null;
					}
					text = "sps3s";
				}
				if (!string.IsNullOrEmpty(webApplicationStartAddress.Authority))
				{
					text = text + Uri.SchemeDelimiter + webApplicationStartAddress.Authority;
					ULS.SendTraceTag(1717645423u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Found start address '{0}'.", text);
					return text;
				}
			}
		}
		return null;
	}

	private static void GrantCrawlPermission(UserProfileApplication profileApplication, string userName)
	{
		if (!string.IsNullOrEmpty(userName))
		{
			ULS.SendTraceTag(1717645424u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Fetching SPCentralAdministrationSecurity...");
			SPCentralAdministrationSecurity administrationAccessControl = profileApplication.GetAdministrationAccessControl();
			if (administrationAccessControl != null)
			{
				ULS.SendTraceTag(1717645425u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Found SPCentralAdministrationSecurity.");
				NTAccount identityReference = new NTAccount(userName);
				SPCentralAdministrationRights allowedRights = (SPCentralAdministrationRights)8uL;
				SPAclAccessRule<SPCentralAdministrationRights> rule = new SPAclAccessRule<SPCentralAdministrationRights>(identityReference, allowedRights);
				ULS.SendTraceTag(1717645426u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Setting access rule for account '{0}'...", userName);
				administrationAccessControl.AddAccessRule(rule);
				ULS.SendTraceTag(1717645427u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Setting SPCentralAdministrationSecurity...");
				profileApplication.SetAdministrationAccessControl(administrationAccessControl);
			}
		}
	}

	private void ProvisionSingleBoxPeopleStartAddress(SearchServiceApplication searchApplication, IContentSource contentSource, string userName)
	{
		try
		{
			ULS.SendTraceTag(1717645428u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "ENTER: Setting up OOB people crawl.");
			if (searchApplication == null)
			{
				throw new ArgumentNullException("searchApplication");
			}
			if (!searchApplication.ShouldSetupOOBPeopleCrawl)
			{
				ULS.SendTraceTag(1717645429u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Skipping people crawl provision...");
				return;
			}
			if (contentSource == null)
			{
				throw new ArgumentNullException("contentSource");
			}
			if (string.IsNullOrEmpty(userName))
			{
				ULS.SendTraceTag(1717645430u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "userName is null or empty.");
				return;
			}
			string name = searchApplication.Name;
			ULS.SendTraceTag(1717645431u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Search application name is '{0}'.", name);
			UserProfileService service = UserProfileService.Service;
			if (!(service != null))
			{
				return;
			}
			ULS.SendTraceTag(1717645432u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Fetching UserProfileApplicationCollection...");
			UserProfileApplicationCollection applications = service.Applications;
			if (applications == null)
			{
				return;
			}
			ULS.SendTraceTag(1717645433u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Fetching UserProfileApplication...");
			foreach (UserProfileApplication item in applications)
			{
				ULS.SendTraceTag(1717645434u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Found one UserProfileApplication.");
				if (!(item != null) || item.Status != SPObjectStatus.Online)
				{
					continue;
				}
				ULS.SendTraceTag(1717645616u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Found one UserProfileApplication '{0}'.", item.Name);
				SPWebService contentService = SPWebService.ContentService;
				if (contentService.WebApplications == null)
				{
					continue;
				}
				string text = null;
				ULS.SendTraceTag(1717645617u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Fetching start address...");
				foreach (SPWebApplication webApplication in contentService.WebApplications)
				{
					text = GetPeopleCrawlStartAddress(webApplication, searchApplication, item);
					if (!string.IsNullOrEmpty(text))
					{
						break;
					}
				}
				if (!string.IsNullOrEmpty(text))
				{
					ULS.SendTraceTag(1717645618u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Adding start address to content source...");
					ProvisionStartAddress(contentSource, text, null);
					GrantCrawlPermission(item, userName);
					searchApplication.ShouldSetupOOBPeopleCrawl = false;
					ULS.SendTraceTag(1717645619u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Preventing OOB people crawl provision from running again...");
					searchApplication.Update();
					break;
				}
				ULS.SendTraceTag(1717645620u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "No start address found.");
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1717645621u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Setting up OOB people crawl aborted: {0}.", ex);
		}
		finally
		{
			ULS.SendTraceTag(1717645622u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "EXIT: Setting up OOB people crawl.");
		}
	}

	internal override void ProvisionContentSources()
	{
		if (!base.IsIndex)
		{
			return;
		}
		string text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Configuration_DefaultContentSource_Name);
		SearchServiceApplication searchApplication = base.GathererApplication.SearchApplication;
		string name = searchApplication.Name;
		IContentSource contentSource = null;
		ULS.SendTraceTag(1684812344u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Search application '{0}': Provision default content source '{1}'.", name, text);
		contentSource = GetContentSource(text);
		bool flag = false;
		if (contentSource == null)
		{
			contentSource = ProvisionContentSource(text, boolFollowDirectories: false, 0, isWssContentSource: true);
			flag = true;
		}
		if (contentSource.HostDepth != 0)
		{
			ULS.SendTraceTag(1684812345u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Search application '{0}': Set HostDepth to 0 on content source '{1}'.", name, text);
			contentSource.HostDepth = 0;
		}
		if (SPServer.LocalServerRole == SPServerRole.SingleServer)
		{
			ULS.SendTraceTag(7905443u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Unexpected usage of SPServerRole.SingleServer detected.  This server role is no longer supported.  Use SPServerRole.SingleServerFarm instead.");
			byte[] array = (byte[])contentSource.IncCrawlTrigger;
			byte[] array2 = (byte[])contentSource.FullCrawlTrigger;
			if (array != null)
			{
				try
				{
					ULS.SendTraceTag(1684812385u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Search application '{0}': Verify correctness of incremental crawl schedule on content source '{1}'.", name, text);
					Schedule.GetSchedule(null, array, null, DateTime.Now);
				}
				catch
				{
					ULS.SendTraceTag(1684812386u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Search application '{0}': Found invalid incremental crawl schedule trigger on content source '{1}'. Removing the schedule trigger...", name, text);
					contentSource.IncCrawlTrigger = null;
					array = null;
				}
			}
			if (array2 != null)
			{
				try
				{
					ULS.SendTraceTag(1684812387u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Search application '{0}': Verify correctness of full crawl schedule on content source '{1}'.", name, text);
					Schedule.GetSchedule(null, array2, null, DateTime.Now);
				}
				catch
				{
					ULS.SendTraceTag(1684812388u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Search application '{0}': Found invalid full crawl schedule trigger on content source '{1}'. Removing the schedule trigger...", name, text);
					contentSource.FullCrawlTrigger = null;
					array2 = null;
				}
			}
			if (flag && array == null && array2 == null)
			{
				ULS.SendTraceTag(1684812389u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Search application '{0}': Creating default incremental crawl schedule to start crawling 5 minutes from now...", name, text);
				DailySchedule dailySchedule = new DailySchedule(base.GathererApplication.SearchApplication);
				dailySchedule.DaysInterval = 1;
				dailySchedule.RepeatInterval = 20;
				dailySchedule.RepeatDuration = 1440;
				DateTime dateTime = DateTime.Now.AddMinutes(5.0);
				dailySchedule.StartHour = dateTime.Hour;
				dailySchedule.StartMinute = dateTime.Minute;
				array = dailySchedule.GetTriggerBytes();
				ULS.SendTraceTag(1684812390u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Search application '{0}': Passing the incremental crawl schedule trigger to the Search NT service...", name, text);
				contentSource.IncCrawlTrigger = array;
				ULS.SendTraceTag(1684812391u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Search application '{0}': Incremental crawl schedule trigger stored successfully.", name, text);
			}
		}
		string strUrl = null;
		string text2 = null;
		Uri uri = null;
		IDictionary dictionary = new HybridDictionary(caseInsensitive: true);
		string text3 = base.GathererApplication.ApplicationObject.DefaultGatheringAccountName;
		if (string.IsNullOrEmpty(text3))
		{
			SearchService searchService = SPServer.Local.ServiceInstances.GetValue<SearchServiceInstance>().Service as SearchService;
			text3 = searchService.ProcessIdentity.Username;
		}
		if (flag)
		{
			ULS.SendTraceTag(1684812392u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Search application '{0}': The default content source has been created. Removing auto creation marks for all start addresses.", name);
			searchApplication.AutomaticallyCreatedStartAddresses.Clear();
			searchApplication.Update();
		}
		ULS.SendTraceTag(1684812393u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Search application '{0}': Provision start addresses in default content source.", name);
		Content content = null;
		SPWebService contentService = SPWebService.ContentService;
		foreach (SPWebApplication webApplication in contentService.WebApplications)
		{
			uri = Microsoft.Office.Server.Search.Administration.PrimaryGathererProject.GetWebApplicationStartAddress(webApplication);
			if (uri == null)
			{
				ULS.SendTraceTag(1684812394u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Search application '{0}': There are no NT-auth'd zones for the application.", name);
				continue;
			}
			SearchServiceApplicationProxy searchServiceApplicationProxy = null;
			SPServiceApplicationProxyGroup serviceApplicationProxyGroup = webApplication.ServiceApplicationProxyGroup;
			foreach (SPServiceApplicationProxy proxy in serviceApplicationProxyGroup.Proxies)
			{
				SearchServiceApplicationProxy searchServiceApplicationProxy2 = proxy as SearchServiceApplicationProxy;
				if (searchServiceApplicationProxy2 != null && searchApplication.IsConnected(searchServiceApplicationProxy2))
				{
					searchServiceApplicationProxy = searchServiceApplicationProxy2;
					break;
				}
			}
			if (searchServiceApplicationProxy == null)
			{
				ULS.SendTraceTag(1684812395u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "web application '{1}' doesn't use search application '{0}', skipping it.", name, uri.ToString());
				continue;
			}
			strUrl = uri.Scheme + Uri.SchemeDelimiter + uri.Authority;
			text2 = strUrl + "/";
			if (webApplication.Properties.Contains("Microsoft.Office.Server.Search.NoIndex"))
			{
				object obj3 = webApplication.Properties["Microsoft.Office.Server.Search.NoIndex"];
				if (obj3 != null && obj3 is int && (int)obj3 != 0)
				{
					ULS.SendTraceTag(1684812396u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Search application '{0}': Web application '{1}' is skipped since it is marked with a NoIndex property.", name, strUrl);
					continue;
				}
			}
			if (!AuthorityPageDefined())
			{
				try
				{
					using SPSite sPSite = webApplication.Sites["/"];
					if (sPSite != null && sPSite.RootWeb != null && sPSite.RootWeb.Provisioned && !sPSite.RootWeb.WebTemplate.Equals("SPSPERS", StringComparison.OrdinalIgnoreCase) && !sPSite.RootWeb.WebTemplate.Equals("SPSMSITEHOST", StringComparison.OrdinalIgnoreCase) && !sPSite.RootWeb.WebTemplate.Equals("SPSMSITE", StringComparison.OrdinalIgnoreCase))
					{
						ProvisionAuthorityPage(uri);
					}
				}
				catch (Exception)
				{
				}
			}
			if (Microsoft.Office.Server.Search.Administration.PrimaryGathererProject.GetWebApplicationStatus(webApplication) == SPObjectStatus.Online)
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.EnsureFullReadAccess(webApplication, text3);
			}
			if (searchApplication.AutomaticallyCreatedStartAddresses.Exists((string value) => value.Equals(strUrl, StringComparison.InvariantCultureIgnoreCase)))
			{
				ULS.SendTraceTag(1684812397u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Search application '{0}': Skipping web application '{1}' because its outbound url '{2}' was automatically added once.", name, webApplication.Id.ToString(), strUrl);
				if (!dictionary.Contains(strUrl))
				{
					ULS.SendTraceTag(1684812398u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Search application '{0}': Adding start address '{1}' for web application '{2}' to list of valid start addresses.", name, strUrl, webApplication.Id.ToString());
					dictionary.Add(strUrl, true);
				}
				continue;
			}
			if (Microsoft.Office.Server.Search.Administration.PrimaryGathererProject.GetWebApplicationStatus(webApplication) != SPObjectStatus.Online)
			{
				ULS.SendTraceTag(1684812399u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Search application '{0}': Skipping '{1}' web application '{2}' ('{3}').", name, webApplication.Status.ToString(), webApplication.Id.ToString("D"), strUrl);
				continue;
			}
			if (dictionary.Contains(strUrl))
			{
				ULS.SendTraceTag(1684812400u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Search application '{0}': Default start address '{1}' already exists in the list of default valid web application addresses. Skipping web application '{2}'.", name, strUrl, webApplication.Id.ToString("D"));
			}
			else
			{
				bool flag2 = false;
				if (content == null)
				{
					content = new Content(searchApplication);
				}
				foreach (ContentSource contentSource2 in content.ContentSources)
				{
					foreach (Uri startAddress in contentSource2.StartAddresses)
					{
						if (startAddress.AbsoluteUri.StartsWith(text2, StringComparison.InvariantCultureIgnoreCase))
						{
							ULS.SendTraceTag(1684812401u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Search application '{0}': Start address '{1}' for web application '{2}' exists as a prefix of start address '{3}'; skipping.", name, uri.AbsoluteUri, webApplication.Id.ToString(), startAddress.AbsoluteUri);
							flag2 = true;
							break;
						}
					}
				}
				ULS.SendTraceTag(1684812402u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Search application '{0}': Adding start address '{1}' for web application '{2}' to list of valid start addresses.", name, strUrl, webApplication.Id.ToString());
				dictionary.Add(strUrl, true);
				if (!flag2)
				{
					ProvisionStartAddress(contentSource, uri);
				}
			}
			ULS.SendTraceTag(1684812403u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Search application '{0}': Start address '{1}' will not be added again (unless one removes the default content source).", name, strUrl);
			searchApplication.AutomaticallyCreatedStartAddresses.Add(strUrl);
			searchApplication.Update();
		}
		if (contentSource.Status != 0)
		{
			ULS.SendTraceTag(1684812599u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Search application '{0}': Skipping start address cleanup phase because the default content source is not idle (status = {1}).", name, Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetGathererStatusString(contentSource.Status));
		}
		if (flag && SPServer.LocalServerRole == SPServerRole.SingleServer)
		{
			ULS.SendTraceTag(1684812642u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Search application '{0}': The default content source has been created. Starting a FULL crawl of the start addresses in this content source...", name);
			contentSource.StartCrawl(0);
		}
		if (!Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsSPFSKU())
		{
			ProvisionSingleBoxPeopleStartAddress(searchApplication, contentSource, text3);
		}
	}
}
