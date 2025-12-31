using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Globalization;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration.TopologyExport;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

[Guid("D4A28D6D-3451-42dc-957B-5DFCADBDEC6C")]
[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
internal sealed class TopologyCommitJobDefinition : Microsoft.Office.Server.Search.Administration.TopologyJobDefinitionBase
{
	private const int sleepDelay = 5000;

	private TopologySettings topologySettings;

	private TopologySettings TopologySettings
	{
		get
		{
			if (topologySettings == null)
			{
				Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus statusObject = Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus.GetStatusObject(base.SearchApplication);
				topologySettings = new TopologySettings(statusObject.TopologySettingsXml);
			}
			return topologySettings;
		}
	}

	public override string Description => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TopologyCommitJob_TimerJobDescription);

	public TopologyCommitJobDefinition()
	{
	}

	private TopologyCommitJobDefinition(SearchServiceApplication application)
		: base(GetJobName(application), GetJobTitle(application), application, Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase.GetServer(application))
	{
	}

	private static string GetJobName(SearchServiceApplication application)
	{
		return string.Format(CultureInfo.InvariantCulture, "TopologyCommitJob-{0}", new object[1] { application.Id.ToString() });
	}

	private static string GetJobTitle(SearchServiceApplication application)
	{
		return string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TopologyCommitJob_TimerJobName), new object[1] { application.Name });
	}

	protected override void ExecuteTopologyJob()
	{
		ULS.SendTraceTag(1684762420u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "TopologyCommitJob started for SearchApplication {0}.", base.SearchApplication.Name);
		Microsoft.Office.Server.Search.Administration.TopologyCommitJobState topologyCommitJobState = Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus.GetStatusObject(base.SearchApplication).State;
		try
		{
			if (topologyCommitJobState != Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.Running && topologyCommitJobState != Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.Canceling)
			{
				ULS.SendTraceTag(1684762421u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "TopologyCommitJob: State of the job is {0}. Exiting.", topologyCommitJobState.ToString());
				return;
			}
			if (topologyCommitJobState == Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.Running)
			{
				ExecuteActivate();
				topologyCommitJobState = Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus.GetStatusObject(base.SearchApplication).State;
			}
			if (topologyCommitJobState == Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.Canceling)
			{
				ExecuteCancel();
			}
		}
		catch (Exception ex)
		{
			Exception e = ex;
			ULS.SendTraceTag(1684762422u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "TopologyCommitJob: exception has been thrown: {0}.", e.ToString());
			Microsoft.Office.Server.Search.Administration.TopologyCommitJobState newState = Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.Failed;
			if (topologyCommitJobState == Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.Canceling)
			{
				newState = Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.FailedCancel;
			}
			Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus.SetProperty(base.SearchApplication, delegate(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus status)
			{
				status.State = newState;
				status.FailureMessage = e.Message;
				status.ExceptionStackTrace = e.StackTrace;
			});
			throw;
		}
	}

	private void ExecuteActivate()
	{
		ProvisionServiceInstances();
		if (IsCanceled())
		{
			return;
		}
		ProvisionAdminSettings();
		if (IsCanceled())
		{
			return;
		}
		ProvisionSearchSettingsDatabase();
		if (IsCanceled())
		{
			return;
		}
		CreateCrawlStores();
		if (IsCanceled())
		{
			return;
		}
		CreateLinksStores();
		if (IsCanceled())
		{
			return;
		}
		CreateAnalyticsReportingStores();
		if (IsCanceled())
		{
			return;
		}
		ActivateCrawlTopology();
		if (IsCanceled())
		{
			return;
		}
		DeleteCrawlStores();
		if (IsCanceled())
		{
			return;
		}
		DeleteLinksStores();
		if (!IsCanceled())
		{
			DeleteAnalyticsReportingStores();
			if (!IsCanceled())
			{
				UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.Finished, 0);
				Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus.SetState(base.SearchApplication, Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.Finished);
			}
		}
	}

	private void ExecuteCancel()
	{
		CancelCrawlTopologyChanges();
		UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.CancelFinished, 0);
		Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus.SetState(base.SearchApplication, Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.Canceled);
	}

	private Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus GetStatusObject()
	{
		return Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus.GetStatusObject(base.SearchApplication);
	}

	internal void UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage stage, int progress)
	{
		Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus.SetProperty(base.SearchApplication, delegate(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus status)
		{
			status.Stage = stage;
			status.StageProgress = progress;
		});
	}

	internal bool IsCanceled()
	{
		Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus statusObject = GetStatusObject();
		return statusObject.State == Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.Canceling;
	}

	private void ProvisionServiceInstances()
	{
		UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.ProvisioningServiceInstances, 0);
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.CompleteSearchServiceInstanceProvisioning(GetServersList(TopologySettings), delegate(int progress)
		{
			UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.ProvisioningServiceInstances, progress);
		});
		UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.ProvisioningServiceInstances, 100);
	}

	private void ProvisionAdminSettings()
	{
		AdminTopologySettings adminTopology = TopologySettings.AdminTopology;
		UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.InitializingAdminSettings, 0);
		if (base.SearchApplication.SearchAdminDatabase == null)
		{
			ULS.SendTraceTag(1684762423u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "TopologyCommitJob: Creating admin database.");
			SearchAdminDatabase searchAdminDatabase = SearchAdminDatabase.CreateInstance(base.Farm, adminTopology.AdminDatabase.ToDatabaseParameters());
			searchAdminDatabase.Update();
			searchAdminDatabase.Provision();
			base.SearchApplication.SearchAdminDatabase = searchAdminDatabase;
			base.SearchApplication.Update();
		}
		else
		{
			base.SearchApplication.SearchAdminDatabase.AddFailoverServiceInstance(adminTopology.AdminDatabase.FailoverInstance);
			base.SearchApplication.SearchAdminDatabase.Update();
			ULS.SendTraceTag(1684762424u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "TopologyCommitJob: Admin database alredy exits. Use failover server: '{0}'", (adminTopology.AdminDatabase.FailoverInstance != null) ? adminTopology.AdminDatabase.FailoverInstance : "");
		}
		UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.InitializingAdminSettings, 50);
		if (!Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ServerNameEquals(adminTopology.AdminComponentServer, base.SearchApplication.AdminComponent.ServerName))
		{
			SPServer value = base.Farm.Servers.GetValue<SPServer>(adminTopology.AdminComponentServer);
			SearchServiceInstance value2 = value.ServiceInstances.GetValue<SearchServiceInstance>();
			base.SearchApplication.SettingsSearchApi.UpdateAdminComponent(value2.Server.Name, value2.Server.Id, value2.DefaultIndexLocation, null);
		}
		UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.InitializingAdminSettings, 100);
	}

	private void ProvisionSearchSettingsDatabase()
	{
		SearchSettingsTopologySettings searchSettingsTopology = TopologySettings.SearchSettingsTopology;
		if (searchSettingsTopology.Database.IsValid)
		{
			UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.InitializingSearchSettingsDatabase, 0);
			if (base.SearchApplication.SearchSettingsDatabase == null)
			{
				ULS.SendTraceTag(6317585u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "TopologyCommitJob: Creating search settings database.");
				SearchSettingsDatabase searchSettingsDatabase = SearchSettingsDatabase.CreateInstance(base.Farm, searchSettingsTopology.Database.ToDatabaseParameters(), SPDatabaseValidation.AttachExisting);
				searchSettingsDatabase.Update();
				searchSettingsDatabase.Provision();
				searchSettingsDatabase.SynchronizeAccessRules(base.SearchApplication);
				base.SearchApplication.SearchSettingsDatabase = searchSettingsDatabase;
				base.SearchApplication.Update();
			}
			else
			{
				base.SearchApplication.SearchSettingsDatabase.AddFailoverServiceInstance(searchSettingsTopology.Database.FailoverInstance);
				base.SearchApplication.SearchSettingsDatabase.Update();
				ULS.SendTraceTag(6317586u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "TopologyCommitJob: SearchSettings database alredy exits. Use failover server: '{0}'", searchSettingsTopology.Database.FailoverInstance ?? "");
			}
			UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.InitializingSearchSettingsDatabase, 100);
		}
	}

	private void CreateCrawlStores()
	{
		UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.CreatingCrawlStores, 0);
		ULS.SendTraceTag(1684762674u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "TopologyCommitJob: Creating crawl stores.");
		int num = 0;
		foreach (CrawlStoreSettings crawlStore2 in TopologySettings.CrawlTopology.CrawlStores)
		{
			CrawlStoreCollection crawlStores = base.SearchApplication.CrawlStores;
			CrawlStore crawlStore = null;
			foreach (CrawlStore item in (IEnumerable<CrawlStore>)crawlStores)
			{
				if (IsSameDatabase(item.Database, crawlStore2.Database))
				{
					crawlStore = item;
					break;
				}
			}
			if (crawlStore == null)
			{
				ULS.SendTraceTag(1684762675u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "TopologyCommitJob: Creating Crawl Store {0} on {1}.", crawlStore2.Database.Name, crawlStore2.Database.Server);
				CrawlStore newCrawlStore = crawlStores.Create(crawlStore2.Database.ToDatabaseParameters());
				Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus.SetProperty(base.SearchApplication, delegate(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus status)
				{
					status.CreatedCrawlStores.Add(newCrawlStore.Id);
				});
			}
			else
			{
				crawlStore.Database.AddFailoverServiceInstance(crawlStore2.Database.FailoverInstance);
				crawlStore.Database.Update();
				ULS.SendTraceTag(1684762676u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "TopologyCommitJob: Crawl Store {0} already exists on server {1}. . Use failover server: '{2}'", crawlStore2.Database.Name, crawlStore2.Database.Server, (crawlStore2.Database.FailoverInstance != null) ? crawlStore2.Database.FailoverInstance : "");
			}
			num++;
			UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.CreatingCrawlStores, 50 + num / TopologySettings.CrawlTopology.CrawlStores.Count);
			if (IsCanceled())
			{
				return;
			}
		}
		UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.CreatingCrawlStores, 100);
	}

	private void CreateLinksStores()
	{
		UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.CreatingLinksStores, 0);
		ULS.SendTraceTag(1835693873u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "TopologyCommitJob: Creating links stores.");
		int num = 0;
		foreach (LinksStoreSettings linksStore2 in TopologySettings.CrawlTopology.LinksStores)
		{
			LinksStoreCollection linksStores = base.SearchApplication.LinksStores;
			LinksStore linksStore = null;
			foreach (LinksStore item in (IEnumerable<LinksStore>)linksStores)
			{
				if (IsSameDatabase(item.Database, linksStore2.Database))
				{
					linksStore = item;
					break;
				}
			}
			if (linksStore == null)
			{
				ULS.SendTraceTag(1835693874u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "TopologyCommitJob: Creating Links Store {0} on {1}.", linksStore2.Database.Name, linksStore2.Database.Server);
				LinksStore newLinksStore = linksStores.Create(linksStore2.Database.ToDatabaseParameters());
				Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus.SetProperty(base.SearchApplication, delegate(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus status)
				{
					status.CreatedLinksStores.Add(newLinksStore.Id);
				});
			}
			else
			{
				linksStore.Database.AddFailoverServiceInstance(linksStore2.Database.FailoverInstance);
				linksStore.Database.Update();
				ULS.SendTraceTag(1835693875u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "TopologyCommitJob: Links Store {0} already exists on server {1}. . Use failover server: '{2}'", linksStore2.Database.Name, linksStore2.Database.Server, (linksStore2.Database.FailoverInstance != null) ? linksStore2.Database.FailoverInstance : "");
			}
			num++;
			UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.CreatingLinksStores, 50 + num / TopologySettings.CrawlTopology.LinksStores.Count);
			if (IsCanceled())
			{
				return;
			}
		}
		UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.CreatingLinksStores, 100);
	}

	private void CreateAnalyticsReportingStores()
	{
		UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.CreatingAnalyticsReportingStores, 0);
		ULS.SendTraceTag(1835693876u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "TopologyCommitJob: Creating Analytics Reporting stores.");
		int num = 0;
		foreach (AnalyticsReportingStoreSettings analyticsReportingStore2 in TopologySettings.AnalyticsReportingStoreCollection.AnalyticsReportingStores)
		{
			AnalyticsReportingStoreCollection analyticsReportingStores = base.SearchApplication.AnalyticsReportingStores;
			AnalyticsReportingStore analyticsReportingStore = null;
			foreach (AnalyticsReportingStore item in (IEnumerable<AnalyticsReportingStore>)analyticsReportingStores)
			{
				if (IsSameDatabase(item.Database, analyticsReportingStore2.Database))
				{
					analyticsReportingStore = item;
					break;
				}
			}
			if (analyticsReportingStore == null)
			{
				ULS.SendTraceTag(1835693877u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "TopologyCommitJob: Creating Analytics Reporting Store {0} on {1}.", analyticsReportingStore2.Database.Name, analyticsReportingStore2.Database.Server);
				AnalyticsReportingStore newAnalyticsReportingStore = analyticsReportingStores.Create(analyticsReportingStore2.Database.ToDatabaseParameters());
				Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus.SetProperty(base.SearchApplication, delegate(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus status)
				{
					status.CreatedAnalyticsReportingStores.Add(newAnalyticsReportingStore.Id);
				});
			}
			else
			{
				analyticsReportingStore.Database.AddFailoverServiceInstance(analyticsReportingStore2.Database.FailoverInstance);
				analyticsReportingStore.Database.Update();
				ULS.SendTraceTag(1835693878u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "TopologyCommitJob: Analytics Reporting Store {0} already exists on server {1}. . Use failover server: '{2}'", analyticsReportingStore2.Database.Name, analyticsReportingStore2.Database.Server, (analyticsReportingStore2.Database.FailoverInstance != null) ? analyticsReportingStore2.Database.FailoverInstance : "");
			}
			num++;
			UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.CreatingLinksStores, 50 + num / TopologySettings.AnalyticsReportingStoreCollection.AnalyticsReportingStores.Count);
			if (IsCanceled())
			{
				return;
			}
		}
		UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.CreatingAnalyticsReportingStores, 100);
	}

	private void CreateCrawlTopology()
	{
		SynchronizeCrawlComponents();
	}

	private void SynchronizeCrawlComponents()
	{
		ULS.SendTraceTag(1684762681u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "TopologyCommitJob: Creating crawl components.");
		Dictionary<string, CrawlComponent> dictionary = new Dictionary<string, CrawlComponent>();
		foreach (CrawlComponent item in (IEnumerable<CrawlComponent>)base.SearchApplication.CrawlComponents)
		{
			dictionary.Add(item.ServerName, item);
		}
		CrawlTopologySettings crawlTopology = TopologySettings.CrawlTopology;
		foreach (CrawlComponentSettings crawlComponent in crawlTopology.CrawlComponents)
		{
			string serverName = crawlComponent.ServerName;
			if (dictionary.ContainsKey(serverName))
			{
				continue;
			}
			SPServer value = SPFarm.Local.Servers.GetValue<SPServer>(serverName);
			if (!(value == null))
			{
				SearchServiceInstance value2 = value.ServiceInstances.GetValue<SearchServiceInstance>();
				if (!(value2 == null) && value2.Status == SPObjectStatus.Online)
				{
					dictionary.Add(serverName, base.SearchApplication.CrawlComponents.Create(value2, crawlComponent.IndexLocation));
				}
			}
		}
	}

	private void ActivateCrawlTopology()
	{
		UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.ActivatingCrawlTopology, 0);
		CreateCrawlTopology();
		UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.ActivatingCrawlTopology, 100);
	}

	private void DeleteCrawlStores()
	{
		UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.DeletingCrawlStores, 0);
		ULS.SendTraceTag(1684762930u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "TopologyCommitJob: Deleting crawl stores (if necessary).");
		foreach (CrawlStore item in (IEnumerable<CrawlStore>)base.SearchApplication.CrawlStores)
		{
			bool flag = false;
			foreach (CrawlStoreSettings crawlStore in TopologySettings.CrawlTopology.CrawlStores)
			{
				if (IsSameDatabase(item.Database, crawlStore.Database))
				{
					flag = true;
					break;
				}
			}
			if (!flag)
			{
				ULS.SendTraceTag(1684762931u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "TopologyCommitJob: Deleting Crawl Store {0} on {1}.", item.Database.Name, item.Database.Server.Name);
				item.Delete();
			}
		}
		UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.DeletingCrawlStores, 100);
	}

	private void DeleteLinksStores()
	{
		UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.DeletingLinksStores, 0);
		ULS.SendTraceTag(1835693879u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "TopologyCommitJob: Deleting links stores (if necessary).");
		foreach (LinksStore item in (IEnumerable<LinksStore>)base.SearchApplication.LinksStores)
		{
			bool flag = false;
			foreach (LinksStoreSettings linksStore in TopologySettings.CrawlTopology.LinksStores)
			{
				if (IsSameDatabase(item.Database, linksStore.Database))
				{
					flag = true;
					break;
				}
			}
			if (!flag)
			{
				ULS.SendTraceTag(1835693880u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "TopologyCommitJob: Deleting Links Store {0} on {1}.", item.Database.Name, item.Database.Server.Name);
				item.Delete();
			}
		}
		UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.DeletingLinksStores, 100);
	}

	private void DeleteAnalyticsReportingStores()
	{
		UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.DeletingAnalyticsReportingStores, 0);
		ULS.SendTraceTag(1835693881u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "TopologyCommitJob: Deleting analytics reporting stores (if necessary).");
		foreach (AnalyticsReportingStore item in (IEnumerable<AnalyticsReportingStore>)base.SearchApplication.AnalyticsReportingStores)
		{
			bool flag = false;
			foreach (AnalyticsReportingStoreSettings analyticsReportingStore in TopologySettings.AnalyticsReportingStoreCollection.AnalyticsReportingStores)
			{
				if (IsSameDatabase(item.Database, analyticsReportingStore.Database))
				{
					flag = true;
					break;
				}
			}
			if (!flag)
			{
				ULS.SendTraceTag(1835694128u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "TopologyCommitJob: Deleting Analytics Reporting Store {0} on {1}.", item.Database.Name, item.Database.Server.Name);
				item.Delete();
			}
		}
		UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.DeletingAnalyticsReportingStores, 100);
	}

	private void CancelCrawlTopologyChanges()
	{
		UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.CancelingCrawlTopologyChanges, 0);
		Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus statusObject = GetStatusObject();
		UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.CancelingCrawlTopologyChanges, 60);
		int num = 0;
		List<Guid> createdCrawlStores = statusObject.CreatedCrawlStores;
		foreach (Guid item in createdCrawlStores)
		{
			CrawlStore crawlStore;
			try
			{
				crawlStore = base.SearchApplication.CrawlStores[item];
			}
			catch (KeyNotFoundException)
			{
				crawlStore = null;
			}
			if (crawlStore != null)
			{
				ULS.SendTraceTag(1684762933u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "TopologyCommitJob: Deleting previously created Crawl Store {0} on {1}.", crawlStore.Database.Name, crawlStore.Database.Server.Name);
				crawlStore.Delete();
			}
			num++;
			UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.CancelingCrawlTopologyChanges, 60 + 30 * num / createdCrawlStores.Count);
		}
		num = 0;
		List<Guid> createdLinksStores = statusObject.CreatedLinksStores;
		foreach (Guid item2 in createdLinksStores)
		{
			LinksStore linksStore;
			try
			{
				linksStore = base.SearchApplication.LinksStores[item2];
			}
			catch (KeyNotFoundException)
			{
				linksStore = null;
			}
			if (linksStore != null)
			{
				ULS.SendTraceTag(1835694129u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "TopologyCommitJob: Deleting previously created Links Store {0} on {1}.", linksStore.Database.Name, linksStore.Database.Server.Name);
				linksStore.Delete();
			}
			num++;
			UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.CancelingCrawlTopologyChanges, 90 + 10 * num / createdCrawlStores.Count);
		}
		UpdateProgress(Microsoft.Office.Server.Search.Administration.TopologyCommitJobStage.CancelingCrawlTopologyChanges, 100);
	}

	private static bool IsSameDatabase(SPDatabase database, DatabaseSettings databaseSettings)
	{
		SqlConnectionStringBuilder sqlConnectionStringBuilder = new SqlConnectionStringBuilder(database.DatabaseConnectionString);
		if (string.Equals(sqlConnectionStringBuilder.DataSource, databaseSettings.Server, StringComparison.OrdinalIgnoreCase))
		{
			return string.Equals(sqlConnectionStringBuilder.InitialCatalog, databaseSettings.Name, StringComparison.OrdinalIgnoreCase);
		}
		return false;
	}

	private static List<SearchServiceInstance> GetServersList(TopologySettings settings)
	{
		SortedList<string, bool> sortedList = new SortedList<string, bool>();
		sortedList.Add(settings.AdminTopology.AdminComponentServer, value: true);
		foreach (CrawlComponentSettings crawlComponent in settings.CrawlTopology.CrawlComponents)
		{
			if (!sortedList.ContainsKey(crawlComponent.ServerName))
			{
				sortedList.Add(crawlComponent.ServerName, value: true);
			}
		}
		return Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetServiceInstancesOnServers<SearchServiceInstance>(sortedList.Keys, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchServiceInstanceDoesNotExist));
	}

	private static void StartManagerServiceInstanceProvisioning(TopologySettings settings)
	{
		SortedList<string, bool> sortedList = new SortedList<string, bool>();
		foreach (QueryPartitionSettings partition in settings.QueryTopology.Partitions)
		{
			foreach (QueryComponentSettings queryComponent in partition.QueryComponents)
			{
				if (!sortedList.ContainsKey(queryComponent.ServerName))
				{
					sortedList.Add(queryComponent.ServerName, value: true);
				}
			}
		}
		List<SearchQueryAndSiteSettingsServiceInstance> serviceInstancesOnServers = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetServiceInstancesOnServers<SearchQueryAndSiteSettingsServiceInstance>(sortedList.Keys, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchWebServiceManagerServiceInstanceDoesNotExist));
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.StartServiceInstanceProvisioning(serviceInstancesOnServers);
	}

	private static void StartAdminWebServiceInstanceProvisioning(TopologySettings settings)
	{
		List<SearchAdminWebServiceInstance> serviceInstancesOnServers = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetServiceInstancesOnServers<SearchAdminWebServiceInstance>(new string[1] { settings.AdminTopology.AdminComponentServer }, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdminWebServiceInstanceDoesNotExist));
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.StartServiceInstanceProvisioning(serviceInstancesOnServers);
	}

	private static Microsoft.Office.Server.Search.Administration.TopologyCommitJobDefinition GetJob(SearchServiceApplication application)
	{
		return Microsoft.Office.Server.Search.Administration.SearchJobDefinitionBase.GetJob<Microsoft.Office.Server.Search.Administration.TopologyCommitJobDefinition>(GetJobName(application));
	}

	private static void EnsureJob(SearchServiceApplication application)
	{
		Microsoft.Office.Server.Search.Administration.TopologyJobDefinitionBase.EnsureJob(application, GetJobName(application), () => new Microsoft.Office.Server.Search.Administration.TopologyCommitJobDefinition(application));
	}

	internal static void Create(SearchServiceApplication searchApp, TopologySettings topology)
	{
		if (SPServer.LocalServerRole == SPServerRole.SingleServer)
		{
			ULS.SendTraceTag(7905441u, ULSCat.msoulscat_WSS_Topology, ULSTraceLevel.Unexpected, "Unexpected usage of SPServerRole.SingleServer detected.  This server role is no longer supported.  Use SPServerRole.SingleServerFarm instead.");
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TopologyChangeInStandaloneInstall));
		}
		topology.Validate();
		Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus statusObject = Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus.GetStatusObject(searchApp);
		Microsoft.Office.Server.Search.Administration.TopologyCommitJobState topologyCommitJobState = statusObject.State;
		if (topologyCommitJobState == Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.Running || topologyCommitJobState == Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.Canceling)
		{
			string message = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TopologyCommitJob_ActivationInProgress);
			throw new InvalidOperationException(message);
		}
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.StartServiceInstanceProvisioning(GetServersList(topology));
		StartManagerServiceInstanceProvisioning(topology);
		StartAdminWebServiceInstanceProvisioning(topology);
		statusObject.State = Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.Running;
		statusObject.Reset(topology);
		statusObject.Update();
		EnsureJob(searchApp);
	}

	internal static void Restart(SearchServiceApplication searchApp)
	{
		Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus statusObject = Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus.GetStatusObject(searchApp);
		Microsoft.Office.Server.Search.Administration.TopologyCommitJobState topologyCommitJobState = statusObject.State;
		if (topologyCommitJobState != Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.Failed && topologyCommitJobState != Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.Running)
		{
			string message = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.TopologyCommitJob_CantRestart);
			throw new InvalidOperationException(message);
		}
		if (topologyCommitJobState == Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.Failed)
		{
			statusObject.State = Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.Running;
			statusObject.Update();
		}
		EnsureJob(searchApp);
	}

	internal static void Cancel(SearchServiceApplication searchApp)
	{
		Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus statusObject = Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus.GetStatusObject(searchApp);
		Microsoft.Office.Server.Search.Administration.TopologyCommitJobState topologyCommitJobState = statusObject.State;
		if (topologyCommitJobState != Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.Canceling)
		{
			Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus.SetState(searchApp, Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.Canceling);
		}
		EnsureJob(searchApp);
	}
}
