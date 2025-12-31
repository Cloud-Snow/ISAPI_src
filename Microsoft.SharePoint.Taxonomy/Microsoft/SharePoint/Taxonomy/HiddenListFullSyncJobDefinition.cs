using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy.Internal;

namespace Microsoft.SharePoint.Taxonomy;

[Guid("01A52025-352C-4dcc-8EA0-140A7DBF53F3")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class HiddenListFullSyncJobDefinition : SPAllSitesJobDefinition
{
	internal const string TimerJobName = "HiddenListFullSyncTimerJob";

	private const string WORKITEMS_KEY = "tax_HiddenListFullSyncWorkItems4";

	private List<Guid> termStoresImported;

	private List<Guid> serviceAppsRestored;

	private bool newDatabase;

	private List<string> currentUpdate;

	internal static List<SPLanguage> InstalledLanguages
	{
		get
		{
			List<SPLanguage> list = new List<SPLanguage>();
			foreach (SPLanguage globalInstalledLanguage in SPLanguageSettings.GetGlobalInstalledLanguages(14))
			{
				list.Add(globalInstalledLanguage);
			}
			foreach (SPLanguage globalInstalledLanguage2 in SPLanguageSettings.GetGlobalInstalledLanguages(15))
			{
				if (!list.Contains(globalInstalledLanguage2))
				{
					list.Add(globalInstalledLanguage2);
				}
			}
			return list;
		}
	}

	public override string DisplayName => Resources.GetString("HiddenListFullSyncTimerJobTitle");

	public override string Description => Resources.GetString("HiddenListFullSyncTimerJob_Description");

	public HiddenListFullSyncJobDefinition()
	{
	}

	internal HiddenListFullSyncJobDefinition(SPWebApplication webApplication)
		: base("HiddenListFullSyncTimerJob", webApplication)
	{
	}

	public override void Execute(SPContentDatabase contentDatabase, SPJobState jobState)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("HiddenListFullSyncJobDefinition.Execute", TaggingUtilities.ReserveTag(7693057u), TaggingUtilities.ReserveTag(7693058u), TaggingUtilities.ReserveTag(7693059u));
		ULS.SendTraceTag(1714845547u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Hidden List full sync timer job starts.");
		CommonUtilities.ConfirmNotNull(contentDatabase, "contentDatabase");
		CommonUtilities.ConfirmNotNull(jobState, "jobState");
		TaxonomyField.CheckAndRegisterTimerJob(contentDatabase.WebApplication);
		if (base.WebApplication.Status != SPObjectStatus.Online)
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7693060u), "Hidden List full sync timer job stopping - web app is not online.");
			return;
		}
		List<int> list = new List<int>();
		termStoresImported = new List<Guid>();
		serviceAppsRestored = new List<Guid>();
		currentUpdate = new List<string>();
		newDatabase = false;
		try
		{
			PersistedHiddenListFullSyncWorkItems child = contentDatabase.GetChild<PersistedHiddenListFullSyncWorkItems>("tax_HiddenListFullSyncWorkItems4");
			if (child == null || (child.ServiceAppsRestored.Count == 0 && child.TermStoresImported.Count == 0 && !child.NewDatabase))
			{
				if (child == null)
				{
					newDatabase = true;
				}
				List<int> list2 = null;
				PersistedInstalledLCIDs persistedInstalledLCIDs = contentDatabase.GetChild<PersistedInstalledLCIDs>("tax_InstalledLCIDs");
				if (persistedInstalledLCIDs == null)
				{
					list2 = new List<int>();
					foreach (SPLanguage installedLanguage in InstalledLanguages)
					{
						list2.Add(installedLanguage.LCID);
					}
					persistedInstalledLCIDs = new PersistedInstalledLCIDs("tax_InstalledLCIDs", contentDatabase, Guid.NewGuid());
					persistedInstalledLCIDs.Lcids = list2;
					persistedInstalledLCIDs.Update();
					newDatabase = true;
				}
				foreach (SPLanguage installedLanguage2 in InstalledLanguages)
				{
					if (!persistedInstalledLCIDs.Lcids.Contains(installedLanguage2.LCID))
					{
						list.Add(installedLanguage2.LCID);
					}
				}
				if (contentDatabase.Sites.Count > 0)
				{
					SPServiceContext context = SPServiceContext.GetContext(contentDatabase.Sites[0]);
					IEnumerable<SPServiceApplicationProxy> proxies = context.GetProxies(typeof(MetadataWebServiceApplicationProxy));
					foreach (MetadataWebServiceApplicationProxy item in proxies)
					{
						ULS.SendTraceTag(1714845549u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Checking for term store restoration in web app {0} for Term Store {1} in HiddenListFullSync timer job", base.WebApplication.Id, item.Name);
						try
						{
							GetTermStoreChanges(item, contentDatabase, list.Count > 0);
						}
						catch (Exception ex)
						{
							sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7693061u), string.Format(CultureInfo.InvariantCulture, "Failed to get full hidden list changes for database {0} and proxy {1}, error was {2}.", new object[3] { contentDatabase.Name, item.Id, ex.Message }));
						}
					}
				}
			}
			else
			{
				serviceAppsRestored = child.ServiceAppsRestored;
				termStoresImported = child.TermStoresImported;
				currentUpdate = child.CurrentUpdate;
				newDatabase = child.NewDatabase;
			}
			if (serviceAppsRestored.Count > 0 || termStoresImported.Count > 0 || newDatabase)
			{
				SetWorkInProgress(contentDatabase, completed: false);
				base.Execute(contentDatabase, jobState);
				if (!jobState.ShouldStop)
				{
					termStoresImported.Clear();
					serviceAppsRestored.Clear();
					newDatabase = false;
					foreach (string item2 in currentUpdate)
					{
						try
						{
							SetLastUpdate(GetGuidFromEntry(item2), contentDatabase, GetTimeFromEntry(item2));
						}
						catch (Exception ex2)
						{
							sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7693062u), string.Format(CultureInfo.InvariantCulture, "Failed to save full hidden list update time for database {0} and proxy {1}, error was {2}.", new object[3]
							{
								contentDatabase.Name,
								GetGuidFromEntry(item2),
								ex2.Message
							}));
						}
					}
					try
					{
						SetWorkInProgress(contentDatabase, completed: true);
					}
					catch (Exception ex3)
					{
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7693063u), string.Format(CultureInfo.InvariantCulture, "Failed to save full hidden list work items for database {0}, error was {1}.", new object[2] { contentDatabase.Name, ex3.Message }));
					}
				}
			}
		}
		catch (Exception ex4)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7693064u), string.Format(CultureInfo.InvariantCulture, "General exception found while trying to get full hidden list changes for database {0}.  Error was {1}.", new object[2] { contentDatabase.Name, ex4.Message }));
		}
		finally
		{
			ULS.SendTraceTag(1714845554u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Verbose, "Hidden List full sync timer job finally block");
		}
		ULS.SendTraceTag(1714845555u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "Hidden List full sync timer job ends.");
		sPReliabilityMonitor.Success();
	}

	private static Guid GetGuidFromEntry(string entry)
	{
		return new Guid(entry.Split('|')[0]);
	}

	private static DateTime GetTimeFromEntry(string entry)
	{
		return new DateTime(long.Parse(entry.Split('|')[1], CultureInfo.InvariantCulture));
	}

	private static string GetEntry(Guid id, DateTime entry)
	{
		return id.ToString() + "|" + entry.Ticks.ToString(CultureInfo.InvariantCulture);
	}

	private static SPList TryGetHiddenList(SPSite site)
	{
		SPList list = null;
		try
		{
			TaxonomyField.TryGetHiddenList(site, out list);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1714845556u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Failed to get hidden list for site {0}, error was {1}.", site.Url, ex.Message);
		}
		return list;
	}

	public override void ProcessSite(SPSite site, SPJobState jobState)
	{
		ULS.SendTraceTag(1714845557u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "HiddenListFullSync timer job started updating site {0}.", site.Url);
		CommonUtilities.ConfirmNotNull(site, "site");
		CommonUtilities.ConfirmNotNull(jobState, "jobState");
		try
		{
			SPList sPList = null;
			TaxonomySession taxonomySession = new TaxonomySession(site);
			if (newDatabase)
			{
				ULS.SendTraceTag(1717777273u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "HiddenListFullSync timer job encountered new database ID {0}, Name(1).  Doing full sync across all termstores", site.ContentDatabase.Id, site.ContentDatabase.Name);
				TaxonomySession taxonomySession2 = new TaxonomySession(site);
				if (sPList == null)
				{
					sPList = TryGetHiddenList(site);
				}
				if (sPList != null)
				{
					foreach (TermStore termStore in taxonomySession2.TermStores)
					{
						termStore.ResyncHiddenList(sPList);
					}
				}
			}
			else
			{
				if (serviceAppsRestored != null && serviceAppsRestored.Count > 0)
				{
					ULS.SendTraceTag(1714845558u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.High, "HiddenListFullSync timer job found service application restore or language add.  Syncing all terms for site {0}.", site.Url);
					if (sPList == null)
					{
						sPList = TryGetHiddenList(site);
					}
					if (sPList != null)
					{
						foreach (Guid item in serviceAppsRestored)
						{
							foreach (TermStore termStore2 in taxonomySession.TermStores)
							{
								if (termStore2.SharedServiceId == item)
								{
									try
									{
										termStore2.ResyncHiddenList(sPList);
									}
									catch (Exception ex)
									{
										ULS.SendTraceTag(1714845559u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Failed to get update hidden list for site {0} and proxy {1}, error was {2}.", site.Url, item, ex.Message);
									}
								}
							}
						}
					}
				}
				if (termStoresImported.Count > 0)
				{
					if (sPList == null)
					{
						sPList = TryGetHiddenList(site);
					}
					if (sPList != null)
					{
						foreach (Guid item2 in termStoresImported)
						{
							TaxonomySession taxonomySession3 = new TaxonomySession(site);
							foreach (TermStore termStore3 in taxonomySession3.TermStores)
							{
								if (termStore3.Id == item2)
								{
									try
									{
										termStore3.ResyncHiddenList(sPList);
									}
									catch (Exception ex2)
									{
										ULS.SendTraceTag(7189530u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "Failed to get update hidden list for site {0} and termstore id {1}, error was {2}.", site.Url, item2, ex2.Message);
									}
									break;
								}
							}
						}
					}
				}
			}
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(1714845560u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Unexpected, "HiddenListFullSync timer job encountered an error while updating site {0}.  Error was {1}.", site.Url, ex3.ToString());
		}
		ULS.SendTraceTag(1731358568u, ULSCat.msoulscat_OSRV_Taxonomy, ULSTraceLevel.Medium, "HiddenListFullSync timer job finished updating site {0}.", site.Url);
	}

	private static DateTime GetLastUpdate(Guid proxyId, SPContentDatabase contentDatabase)
	{
		DateTime result = DateTime.MinValue;
		PersistedTimeStamp child = contentDatabase.GetChild<PersistedTimeStamp>("TimeOfLastTaxonomyUpdate" + proxyId.ToString());
		if (child != null)
		{
			result = child.LastUpdate;
		}
		return result;
	}

	private static void SetLastUpdate(Guid proxyId, SPContentDatabase contentDatabase, DateTime lastUpdate)
	{
		PersistedTimeStamp persistedTimeStamp = contentDatabase.GetChild<PersistedTimeStamp>("TimeOfLastTaxonomyUpdate" + proxyId.ToString());
		if (persistedTimeStamp == null)
		{
			persistedTimeStamp = new PersistedTimeStamp("TimeOfLastTaxonomyUpdate" + proxyId.ToString(), contentDatabase, Guid.NewGuid());
		}
		persistedTimeStamp.LastUpdate = lastUpdate;
		persistedTimeStamp.Update();
	}

	private void SetWorkInProgress(SPContentDatabase contentDatabase, bool completed)
	{
		PersistedHiddenListFullSyncWorkItems persistedHiddenListFullSyncWorkItems = contentDatabase.GetChild<PersistedHiddenListFullSyncWorkItems>("tax_HiddenListFullSyncWorkItems4");
		if (persistedHiddenListFullSyncWorkItems == null)
		{
			persistedHiddenListFullSyncWorkItems = new PersistedHiddenListFullSyncWorkItems("tax_HiddenListFullSyncWorkItems4", contentDatabase, Guid.NewGuid());
		}
		persistedHiddenListFullSyncWorkItems.ServiceAppsRestored = serviceAppsRestored;
		persistedHiddenListFullSyncWorkItems.TermStoresImported = termStoresImported;
		persistedHiddenListFullSyncWorkItems.CurrentUpdate = currentUpdate;
		persistedHiddenListFullSyncWorkItems.NewDatabase = newDatabase;
		persistedHiddenListFullSyncWorkItems.Update();
		if (!completed)
		{
			return;
		}
		PersistedInstalledLCIDs child = contentDatabase.GetChild<PersistedInstalledLCIDs>("tax_InstalledLCIDs");
		bool flag = false;
		if (!(child != null))
		{
			return;
		}
		foreach (SPLanguage installedLanguage in InstalledLanguages)
		{
			if (!child.Lcids.Contains(installedLanguage.LCID))
			{
				child.Lcids.Add(installedLanguage.LCID);
				flag = true;
			}
		}
		if (flag)
		{
			child.Update();
		}
	}

	private static List<ChangedItem> GetChangesForFullListSync(MetadataWebServiceApplicationProxy proxy, Guid contentDbId, DateTime sinceTime)
	{
		DataAccessManager dataAccessManager = new DataAccessManager(proxy, Guid.Empty);
		if (Guid.Empty == contentDbId)
		{
			return dataAccessManager.GetChangesForFullListSync(sinceTime);
		}
		return dataAccessManager.GetChangesForFullListSyncForDatabase(contentDbId, sinceTime);
	}

	private void GetTermStoreChanges(MetadataWebServiceApplicationProxy proxy, SPContentDatabase contentDatabase, bool forceUpdateOfAllSites)
	{
		if (proxy.GetIsServiceDataMapEnabled())
		{
			List<Guid> list = null;
			try
			{
				list = ContentDatabaseHelpers.GetMappedDatabasesForAllPartitionsInDatabase(contentDatabase, proxy);
			}
			catch (Exception ex)
			{
				ULS.SendExceptionTag(7223179u, ULSCat.msoulscat_OSRV_Taxonomy, ex, "UpdateHiddenListJob: Error mapping database with Taxonomy extension for content database {0}. Database will be skipped.", contentDatabase.Id);
			}
			if (list == null)
			{
				return;
			}
			{
				foreach (Guid item in list)
				{
					GetTermStoreChanges(proxy, contentDatabase, item, forceUpdateOfAllSites);
				}
				return;
			}
		}
		GetTermStoreChanges(proxy, contentDatabase, Guid.Empty, forceUpdateOfAllSites);
	}

	private void GetTermStoreChanges(MetadataWebServiceApplicationProxy proxy, SPContentDatabase contentDatabase, Guid contentDatabaseId, bool forceUpdateOfAllSites)
	{
		Guid guid = ((Guid.Empty == contentDatabaseId) ? proxy.Id : contentDatabaseId);
		DateTime dateTime = GetLastUpdate(guid, contentDatabase);
		if (dateTime == DateTime.MinValue)
		{
			dateTime = dateTime.AddYears(2000);
		}
		List<ChangedItem> changesForFullListSync = GetChangesForFullListSync(proxy, contentDatabaseId, dateTime);
		DateTime dateTime2 = DateTime.MinValue;
		if (changesForFullListSync.Count == 0 && forceUpdateOfAllSites)
		{
			serviceAppsRestored.Add(proxy.Id);
		}
		foreach (ChangedItem item in changesForFullListSync)
		{
			if (item is ChangedTermStore changedTermStore)
			{
				if (changedTermStore.Operation == ChangedOperationType.Restore || forceUpdateOfAllSites)
				{
					serviceAppsRestored.Add(proxy.Id);
				}
				if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.MinDBImportFinished) && changedTermStore.Operation == ChangedOperationType.Import)
				{
					termStoresImported.Add(changedTermStore.Id);
				}
				DateTime changedTime = changedTermStore.ChangedTime;
				if (changedTime > dateTime2)
				{
					dateTime2 = changedTime;
				}
			}
		}
		currentUpdate.Add(GetEntry(guid, dateTime2));
	}
}
