using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Threading;
using Microsoft.Ceres.ContentEngine.Services.Admin;
using Microsoft.Ceres.CoreServices.Admin;
using Microsoft.Ceres.CoreServices.Tools.Management.Client;
using Microsoft.Ceres.SearchCore.Admin;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.ContentProcessing.Feeding;

namespace Microsoft.Office.Server.Search.Administration.Topology;

internal class ContentProcessingTopologyHandler : Microsoft.Office.Server.Search.Administration.Topology.CeresTopologyHandler
{
	private static readonly object mutex = new object();

	private static DateTime? fmLastAttempt;

	private static DateTime? fmLastPopulateAttempt;

	public ContentProcessingTopologyHandler(Microsoft.Office.Server.Search.Administration.Topology.SearchTopologyManager manager)
		: base(manager, typeof(ContentProcessingComponent))
	{
	}

	private static string GetContentDistributorProperty(SearchServiceApplication searchServiceApplication)
	{
		string result = null;
		try
		{
			result = searchServiceApplication.SearchApi.GetConnectorProperty("ContentDistributor");
		}
		catch (KeyNotFoundException)
		{
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(919579u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unknown exception {0} while trying to read connector property ContentDistributor.\n{1}", ex2, ex2.StackTrace);
		}
		return result;
	}

	public override void ActivateTopology(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology topology)
	{
		try
		{
			string contentDistributorProperty = GetContentDistributorProperty(Manager.SearchApplication);
			IOrderedEnumerable<ContentProcessingComponent> orderedEnumerable = from x in topology.Components.OfType<ContentProcessingComponent>()
				orderby x.Name
				select x;
			string text = string.Empty;
			foreach (ContentProcessingComponent item in orderedEnumerable)
			{
				NodeInfo nodeInformation = GetNodeInformation(item);
				string text2 = $"net.tcp://{nodeInformation.Host}/{Manager.SystemName}/{nodeInformation.Name}/ContentSubmissionServices/content";
				text = ((!string.IsNullOrEmpty(text)) ? (text + "," + text2) : text2);
			}
			if (!string.Equals(text, contentDistributorProperty, StringComparison.OrdinalIgnoreCase))
			{
				ULS.SendTraceTag(919580u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Updating ContentDistributor setting for application {0} from '{1}' to '{2}'", Manager.SearchApplication.DisplayName, contentDistributorProperty, text);
				Manager.SearchApplication.SearchApi.SetConnectorProperty("ContentDistributor", text);
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(919581u, ULSCat.msoulscat_SEARCH_Admin, ex, "failed to set default ContentDistributor for application {0}", Manager.SearchApplication.DisplayName);
		}
	}

	public override void RedistributeData(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology previousTopology, Microsoft.Office.Server.Search.Administration.Topology.SearchTopology newTopology)
	{
		lock (mutex)
		{
			PopulateFeedingStorageWithTenants(newTopology);
			DoFeedingManagerIteration();
		}
		IContentProcessingComponent contentPushSetting = GetContentPushSetting(Manager.SearchApplication);
		if (contentPushSetting != null)
		{
			UpdateContentPushSetting(Manager.SystemManager, contentPushSetting);
		}
	}

	private static IContentProcessingComponent GetContentPushSetting(SearchServiceApplication searchServiceApplication)
	{
		Microsoft.Office.Server.Search.Administration.Topology.ContentPushSettings contentPushSettings = new Microsoft.Office.Server.Search.Administration.Topology.ContentPushSettings();
		contentPushSettings.EndPointAddress = GetContentPushSettingAsProperty(searchServiceApplication, "SearchContentService_Endpoint", out var found);
		if (!found)
		{
			return null;
		}
		contentPushSettings.ContentFarmId = GetContentPushSettingAsProperty(searchServiceApplication, "SearchContentService_ContentFarmId", out found);
		contentPushSettings.FarmId = GetContentPushSettingAsProperty(searchServiceApplication, "SearchContentService_FarmId", out found);
		contentPushSettings.NumberOfFlows = GetContentPushSettingAsProperty(searchServiceApplication, "SearchContentService_Flows", out found);
		contentPushSettings.ServiceTenant = GetContentPushSettingAsProperty(searchServiceApplication, "SearchContentService_ServiceTenant", out found);
		contentPushSettings.TestId = GetContentPushSettingAsProperty(searchServiceApplication, "SearchContentService_TestId", out found);
		contentPushSettings.SsaPaused = searchServiceApplication.IsPaused() > 0;
		return contentPushSettings;
	}

	private static string GetContentPushSettingAsProperty(SearchServiceApplication searchServiceApplication, string key, out bool found)
	{
		try
		{
			string result = searchServiceApplication.GetProperty(key) as string;
			found = true;
			return result;
		}
		catch (FileNotFoundException)
		{
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(6919298u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unknown exception {0} while trying to get settings for content push service.\n{1}", ex2, ex2.StackTrace);
		}
		found = false;
		return null;
	}

	private void UpdateContentPushSetting(AbstractSystemClient systemManager, IContentProcessingComponent comp)
	{
		try
		{
			IContentEngineAdminAgent managementAgentClient = systemManager.GetManagementAgentClient<IContentEngineAdminAgent>(systemManager.NodeName, "ContentTransformation/ContentEngine");
			if (managementAgentClient.UpdatePushServiceSettings(comp.EndPointAddress, comp.ServiceTenant, comp.ContentFarmId, comp.FarmId, comp.NumberOfFlows, comp.TestId, comp.SsaPaused))
			{
				ULS.SendTraceTag(6919299u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Updating service ContentPushSettings for {0}. EndPoint = {1}", Manager.SearchApplication.DisplayName, comp.EndPointAddress);
				managementAgentClient.PushConfiguration();
				ActivateUpdates();
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(6919300u, ULSCat.msoulscat_SEARCH_Admin, ex, "Failed to update ContentPush service settings for {0}", Manager.SearchApplication.DisplayName);
		}
	}

	private void DoFeedingManagerIteration()
	{
		try
		{
			int value = 1000000;
			int value2 = 0;
			GetFeedingProperty("RecrawlTenantTimeInterval", ref value2);
			if (value2 == 0)
			{
				ULS.SendTraceTag(5252702u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.VerboseEx, "[Feeding manager] Feature is turned off");
				return;
			}
			GetFeedingProperty("RecrawlTenantCapacity", ref value);
			DateTime utcNow = DateTime.UtcNow;
			if (fmLastAttempt.HasValue && (utcNow - fmLastAttempt.Value).TotalMinutes < (double)value2)
			{
				ULS.SendTraceTag(5022873u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.VerboseEx, "[Feeding manager] Feeding manager already run within last {0} mins hence, won’t be run now. Last run attempt is at: {1}.", value2, fmLastAttempt);
				return;
			}
			FeedingManager feedingManager = new FeedingManager();
			Microsoft.Office.Server.Search.ContentProcessing.Feeding.SearchAdminFeedingStorage storage = new Microsoft.Office.Server.Search.ContentProcessing.Feeding.SearchAdminFeedingStorage(new Microsoft.Office.Server.Search.Administration.FailoverSqlSession(Manager.SearchApplication.SearchAdminDatabase.SqlSession));
			Microsoft.Office.Server.Search.ContentProcessing.Feeding.SharePointRecrawlProvider spRecrawlProvider = new Microsoft.Office.Server.Search.ContentProcessing.Feeding.SharePointRecrawlProvider(Manager.SearchApplication);
			Microsoft.Office.Server.Search.ContentProcessing.Feeding.CrawlerFeedingProvider provider = new Microsoft.Office.Server.Search.ContentProcessing.Feeding.CrawlerFeedingProvider(spRecrawlProvider);
			feedingManager.FeedingManagerCapacity = value;
			feedingManager.SetStorage(storage);
			feedingManager.AddProvider(provider);
			feedingManager.DoIteration();
			fmLastAttempt = utcNow;
		}
		catch (ThreadAbortException)
		{
		}
		catch (OutOfMemoryException)
		{
			throw;
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(5022874u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "[Feeding manager] Exception with the current iteration of the feeding manager. {0}. \n{1}", ex3, ex3.StackTrace);
		}
	}

	private void PopulateFeedingStorageWithTenants(Microsoft.Office.Server.Search.Administration.Topology.SearchTopology topology)
	{
		int value = 0;
		GetFeedingProperty("PopulateTimeInterval", ref value);
		if (value == 0)
		{
			ULS.SendTraceTag(5252703u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.VerboseEx, "[Tenant data] Feature is turned off");
			return;
		}
		DateTime utcNow = DateTime.UtcNow;
		if (fmLastPopulateAttempt.HasValue && (utcNow - fmLastPopulateAttempt.Value).TotalHours < (double)value)
		{
			ULS.SendTraceTag(5022875u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.VerboseEx, "[Tenant data] populate tenants already run within last {0} hours hence, won’t be run now. Last run attempt is at: {1}.", value, fmLastPopulateAttempt);
			return;
		}
		Microsoft.Office.Server.Search.Administration.Topology.IndexControllerManagementAgentWrapper indexControllerManagementAgentWrapper = new Microsoft.Office.Server.Search.Administration.Topology.IndexControllerManagementAgentWrapper(topology, Manager);
		try
		{
			IList<TenantSize> allTenantsSize = indexControllerManagementAgentWrapper.GetAllTenantsSize();
			ULS.SendTraceTag(5022876u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "[Tenant data] Number of tenants found: {0}", allTenantsSize.Count);
			Microsoft.Office.Server.Search.ContentProcessing.Feeding.SearchAdminFeedingStorage searchAdminFeedingStorage = new Microsoft.Office.Server.Search.ContentProcessing.Feeding.SearchAdminFeedingStorage(new Microsoft.Office.Server.Search.Administration.FailoverSqlSession(Manager.SearchApplication.SearchAdminDatabase.SqlSession));
			int num = 0;
			foreach (TenantSize item in allTenantsSize)
			{
				try
				{
					if (searchAdminFeedingStorage.Exist(item.TenantId))
					{
						searchAdminFeedingStorage.UpdateSize(item.TenantId, (int)item.Size);
					}
					else
					{
						searchAdminFeedingStorage.Save(item.TenantId, (int)item.Size);
					}
					ULS.SendTraceTag(5022877u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.VerboseEx, "[Tenant data] Tenant Id: {0}, size: {1} modified/added to the feeding storage", item.TenantId, item.Size);
					num++;
				}
				catch (ThreadAbortException)
				{
				}
				catch (OutOfMemoryException)
				{
					throw;
				}
				catch (Exception ex3)
				{
					ULS.SendTraceTag(5022878u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "[Tenant data] Tenant Id: {0}, size: {1} error adding to the storage. {2}, {3}", item.TenantId, item.Size, ex3.Message, ex3.StackTrace);
				}
			}
			ULS.SendTraceTag(5022879u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "[Tenant data] Tenants saved or modified: {0}", num);
			searchAdminFeedingStorage.DeleteUnusedTenants(utcNow);
		}
		catch (ThreadAbortException)
		{
		}
		catch (OutOfMemoryException)
		{
			throw;
		}
		catch (Exception ex6)
		{
			ULS.SendTraceTag(5022880u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "[Tenant data] Error: {0}. {1}", ex6.Message, ex6.StackTrace);
		}
		fmLastPopulateAttempt = utcNow;
	}

	private void GetFeedingProperty(string name, ref int value)
	{
		try
		{
			object property = Manager.SearchApplication.GetProperty(name);
			if (property != null)
			{
				value = (int)property;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(5022881u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.VerboseEx, "[Feeding manager] Exception with the current iteration of the feeding manager. {0}. \n{1}", ex, ex.StackTrace);
		}
	}

	public static List<Uri> GetCtsAddresses(SearchServiceApplication searchApplication)
	{
		string contentDistributorProperty = GetContentDistributorProperty(searchApplication);
		if (string.IsNullOrEmpty(contentDistributorProperty))
		{
			return new List<Uri>();
		}
		string[] array = contentDistributorProperty.Split(',');
		List<Uri> list = new List<Uri>(array.Length);
		list.AddRange(array.Select((string ctsNode) => new Uri(ctsNode)));
		return list;
	}
}
