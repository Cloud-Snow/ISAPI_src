using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.IO;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Publishing.Navigation;
using Microsoft.SharePoint.Taxonomy;
using Microsoft.SharePoint.Taxonomy.Internal;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.WebServices;

internal class ChangedWebsCalculator : IDisposable
{
	private class WebUniqueIdentifier : Tuple<Guid, Guid>
	{
		public Guid WebId;

		public Guid SiteId;

		public WebUniqueIdentifier(Guid webId, Guid siteId)
			: base(webId, siteId)
		{
			WebId = webId;
			SiteId = siteId;
		}
	}

	private class PartitionData
	{
		public DataAccessManager DataAccessManagerForPartion;

		public List<Guid> TermSetIds;

		public PartitionData(DataAccessManager dataAccessManagerForPartion)
		{
			DataAccessManagerForPartion = dataAccessManagerForPartion;
			TermSetIds = new List<Guid>();
		}
	}

	private SPContentDatabase contentDb;

	private ChangeToken changeTokenStart;

	private Dictionary<WebUniqueIdentifier, ChangeType> changedWebsDictionary;

	private Dictionary<Guid, ChangeType> changedSitesDictionary;

	private Dictionary<Guid, Guid> siteToSiteSubscriptionMapping;

	private static SPChangeQuery GetChangedWebsQuery()
	{
		SPChangeQuery sPChangeQuery = new SPChangeQuery(AllChangeObjectTypes: false, AllChangeTypes: false);
		sPChangeQuery.Web = true;
		sPChangeQuery.Site = true;
		sPChangeQuery.Delete = true;
		return sPChangeQuery;
	}

	private static SPChangeQuery GetSecurityChangesQuery()
	{
		SPChangeQuery sPChangeQuery = new SPChangeQuery(AllChangeObjectTypes: true, AllChangeTypes: false);
		sPChangeQuery.RoleAssignmentAdd = true;
		sPChangeQuery.RoleAssignmentDelete = true;
		sPChangeQuery.RoleDefinitionAdd = true;
		sPChangeQuery.RoleDefinitionDelete = true;
		sPChangeQuery.RoleDefinitionUpdate = true;
		sPChangeQuery.GroupMembershipAdd = true;
		sPChangeQuery.GroupMembershipDelete = true;
		return sPChangeQuery;
	}

	public ChangedWebsCalculator(SPContentDatabase contentDatabase, ChangeToken startChangeToken)
	{
		CommonUtilities.ConfirmNotNull(contentDatabase, "contentDatabase");
		contentDb = contentDatabase;
		changeTokenStart = startChangeToken;
		changedWebsDictionary = new Dictionary<WebUniqueIdentifier, ChangeType>();
		changedSitesDictionary = new Dictionary<Guid, ChangeType>();
		siteToSiteSubscriptionMapping = new Dictionary<Guid, Guid>();
	}

	public List<IPageable> GetChangedWebs()
	{
		List<IPageable> list = new List<IPageable>();
		SPChangeToken spChangeTokenStart = new SPChangeToken(changeTokenStart.ContentPartitionChangeToken);
		GetChangedWebsFromSharePoint(spChangeTokenStart);
		GetChangedWebsFromTaxonomy(changeTokenStart.TimeAdded);
		if (changedWebsDictionary != null && changedWebsDictionary.Count > 0)
		{
			foreach (WebUniqueIdentifier key in changedWebsDictionary.Keys)
			{
				ContentWebWrapper contentWebWrapper = new ContentWebWrapper();
				FriendlyUrlBasedWeb friendlyUrlBasedWeb = new FriendlyUrlBasedWeb();
				friendlyUrlBasedWeb.WebId = key.WebId;
				friendlyUrlBasedWeb.SiteId = key.SiteId;
				friendlyUrlBasedWeb.TypeOfChange = changedWebsDictionary[key];
				contentWebWrapper.Web = friendlyUrlBasedWeb;
				list.Add(contentWebWrapper);
			}
		}
		ULS.SendTraceTag(901213u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "GetChangedWebs : Returning {0} changed webs in content db id = '{1}'", list.Count, contentDb.Id);
		return list;
	}

	private void GetChangedWebsFromTaxonomy(DateTime lastChangeTime)
	{
		checked
		{
			using (new SPMonitoredScope("TopicPagesConnector.GetChangedWebsFromTaxonomy", 30000u))
			{
				Dictionary<Guid, SharedTermSet> changedTermSets = GetChangedTermSets(lastChangeTime);
				int num = 0;
				if (changedTermSets != null && changedTermSets.Count > 0)
				{
					foreach (KeyValuePair<Guid, SharedTermSet> item in changedTermSets)
					{
						SharedTermSet value = item.Value;
						List<NavigationTermSetAttachedWeb> list = new List<NavigationTermSetAttachedWeb>();
						list.AddRange(EditableNavigationTermSet.GetAttachedWebHistoryFromPropertyBag(value.CustomProperties));
						NavigationTermSetAttachedWeb attachedWebFromPropertyBag = EditableNavigationTermSet.GetAttachedWebFromPropertyBag(value.CustomProperties);
						WebUniqueIdentifier webUniqueIdentifier = null;
						if (attachedWebFromPropertyBag != null)
						{
							webUniqueIdentifier = GetAttachedWebId(attachedWebFromPropertyBag);
							if (changedWebsDictionary.TryGetValue(webUniqueIdentifier, out var value2) && value2 == ChangeType.Delete)
							{
								ULS.SendTraceTag(7897859u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "GetChangedWebsFromTaxonomy : webId '{0}' has been deleted. Don't process taxonomy changes.", webUniqueIdentifier.WebId);
								continue;
							}
							if (changedSitesDictionary.TryGetValue(webUniqueIdentifier.SiteId, out var value3) && value3 == ChangeType.Delete)
							{
								changedWebsDictionary[webUniqueIdentifier] = ChangeType.Delete;
								num++;
								ULS.SendTraceTag(7897860u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "GetChangedWebsFromTaxonomy : Web Id = '{0}', Site Id = '{1}'. db id = '{2}'. Deleted", webUniqueIdentifier.WebId, webUniqueIdentifier.SiteId, contentDb.Id);
								continue;
							}
							if (!IsFromCurrentContentDatabase(webUniqueIdentifier))
							{
								ULS.SendTraceTag(7897861u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "GetChangedWebsFromTaxonomy : Web Id = '{0}' is not part of current content db that we are processing.", webUniqueIdentifier.WebId, contentDb.Id);
								continue;
							}
							if (attachedWebFromPropertyBag.Timestamp > lastChangeTime)
							{
								changedWebsDictionary[webUniqueIdentifier] = ChangeType.Add;
								num++;
								ULS.SendTraceTag(901215u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "GetChangedWebsFromTaxonomy : Web Id = '{0}', Site Id = '{1}'. db id = '{2}'. Added", webUniqueIdentifier.WebId, webUniqueIdentifier.SiteId, contentDb.Id);
							}
							else if (!changedWebsDictionary.ContainsKey(webUniqueIdentifier))
							{
								changedWebsDictionary[webUniqueIdentifier] = ChangeType.Update;
								num++;
								ULS.SendTraceTag(1680069u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "GetChangedWebsFromTaxonomy : Web Id = '{0}', Site Id = '{1}'. db id = '{2}'. Updated", webUniqueIdentifier.WebId, webUniqueIdentifier.SiteId, contentDb.Id);
							}
						}
						foreach (NavigationTermSetAttachedWeb item2 in list)
						{
							webUniqueIdentifier = GetAttachedWebId(item2);
							if ((!changedWebsDictionary.TryGetValue(webUniqueIdentifier, out var value4) || value4 != ChangeType.Delete) && ((changedSitesDictionary.TryGetValue(item2.SiteId, out var value5) && value5 == ChangeType.Delete) || (item2.Timestamp > lastChangeTime && IsFromCurrentContentDatabase(webUniqueIdentifier))))
							{
								changedWebsDictionary[webUniqueIdentifier] = ChangeType.Delete;
								num++;
								ULS.SendTraceTag(1680070u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "GetChangedWebsFromTaxonomy : Web Id = '{0}', Site Id = '{1}'. db id = '{2}'. Deleted.", webUniqueIdentifier.WebId, webUniqueIdentifier.SiteId, contentDb.Id);
							}
						}
					}
				}
				ULS.SendTraceTag(1680071u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "GetChangedWebsFromTaxonomy : Returning {0} changed webs (determined by taxonomy service). db id = '{1}'", num, contentDb.Id);
			}
		}
	}

	private bool IsFromCurrentContentDatabase(WebUniqueIdentifier id)
	{
		bool result = false;
		try
		{
			using SPSite sPSite = new SPSite(id.SiteId);
			if (sPSite.ContentDatabase.Id == contentDb.Id)
			{
				result = true;
				ULS.SendTraceTag(901216u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "IsFromCurrentContentDatabase : Added web id '{0}' to the list of webs for db = {1}", id.WebId, contentDb.Id);
			}
			else
			{
				ULS.SendTraceTag(901217u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "IsFromCurrentContentDatabase : Skipped web id '{0}' since it is in db {1} and not {2}", id.WebId, sPSite.ContentDatabase.Id, contentDb.Id);
			}
		}
		catch (FileNotFoundException ex)
		{
			ULS.SendTraceTag(2373660u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "IsFromCurrentContentDatabase : Failed to fetch web with id {0}: {1}.", id.WebId, ex.ToString());
			result = false;
		}
		return result;
	}

	private static WebUniqueIdentifier GetAttachedWebId(NavigationTermSetAttachedWeb attachedWeb)
	{
		WebUniqueIdentifier result = null;
		if (attachedWeb != null)
		{
			result = new WebUniqueIdentifier(attachedWeb.WebId, attachedWeb.SiteId);
		}
		return result;
	}

	private Dictionary<Guid, SharedTermSet> GetChangedTermSets(DateTime lastChangeTime)
	{
		Dictionary<Guid, SharedTermSet> dictionary = new Dictionary<Guid, SharedTermSet>();
		Dictionary<Guid, PartitionData> dictionary2 = new Dictionary<Guid, PartitionData>();
		foreach (MetadataWebServiceApplicationProxy proxy in MetadataWebServiceApplicationProxy.GetProxies())
		{
			if (proxy.Status != SPObjectStatus.Online)
			{
				ULS.SendTraceTag(901218u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "GetChangedTermSets : Skipped proxy {0} because it is not online", proxy.Id.ToString());
				continue;
			}
			DataAccessManager dataAccessManager = new DataAccessManager(proxy, Guid.Empty);
			List<DataAccessManager.TermSetChange> list;
			if (proxy.GetIsServiceDataMapEnabled())
			{
				List<Guid> mappedDatabasesForAllPartitionsInDatabase = ContentDatabaseHelpers.GetMappedDatabasesForAllPartitionsInDatabase(contentDb, proxy);
				list = new List<DataAccessManager.TermSetChange>();
				foreach (Guid item in mappedDatabasesForAllPartitionsInDatabase)
				{
					List<DataAccessManager.TermSetChange> changedTermSetsForDatabase = dataAccessManager.GetChangedTermSetsForDatabase(item, lastChangeTime, "_Sys_Nav_AttachedWebHistory", string.Empty);
					list.AddRange(changedTermSetsForDatabase);
				}
			}
			else
			{
				list = dataAccessManager.GetChangedTermSets(lastChangeTime, "_Sys_Nav_AttachedWebHistory", string.Empty);
			}
			List<DataAccessManager.TermSetChange> changesForCurrentDatabase = GetChangesForCurrentDatabase(list);
			foreach (DataAccessManager.TermSetChange item2 in changesForCurrentDatabase)
			{
				PartitionData partitionData = null;
				if (!dictionary2.ContainsKey(item2.PartitionId))
				{
					dictionary2[item2.PartitionId] = new PartitionData(new DataAccessManager(proxy, item2.PartitionId));
				}
				partitionData = dictionary2[item2.PartitionId];
				partitionData.TermSetIds.Add(item2.TermSetId);
			}
			foreach (KeyValuePair<Guid, PartitionData> item3 in dictionary2)
			{
				List<SharedItem> termSets = item3.Value.DataAccessManagerForPartion.GetTermSets(item3.Value.TermSetIds);
				foreach (SharedItem item4 in termSets)
				{
					if (item4 is SharedTermSet sharedTermSet)
					{
						dictionary[sharedTermSet.UniqueId] = sharedTermSet;
						continue;
					}
					ULS.SendTraceTag(901219u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "GetChangedTermSets : TermSet with UniqueId '{0}' is not a SharedTermSet", item4.UniqueId);
				}
			}
		}
		ULS.SendTraceTag(901248u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "GetChangedTermSets : Returning {0} termsets", dictionary?.Count ?? 0);
		return dictionary;
	}

	private List<DataAccessManager.TermSetChange> GetChangesForCurrentDatabase(List<DataAccessManager.TermSetChange> changes)
	{
		List<DataAccessManager.TermSetChange> list = new List<DataAccessManager.TermSetChange>();
		if (changes == null || changes.Count == 0)
		{
			return changes;
		}
		SPSiteSubscriptionCollection siteSubscriptions;
		try
		{
			siteSubscriptions = contentDb.SiteSubscriptions;
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(6095364u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "GetChangesForCurrentDatabase : No filtering due to SqlException '{0}' when fetching db.SiteSubscriptions for db = '{1}'", ex, contentDb.Id);
			return changes;
		}
		if (siteSubscriptions == null || siteSubscriptions.Count == 0)
		{
			ULS.SendTraceTag(6063773u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Unexpected, "GetChangesForCurrentDatabase : No filtering done because db.SiteSubscriptions is null or empty for db = '{0}'", contentDb.Id);
			return changes;
		}
		foreach (DataAccessManager.TermSetChange change in changes)
		{
			SPSiteSubscription sPSiteSubscription = siteSubscriptions[change.PartitionId];
			if (sPSiteSubscription != null)
			{
				ULS.SendTraceTag(6063774u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "GetChangesForCurrentDatabase : Added term set changes on partition id '{0}' since it belongs to db = '{1}'", change.PartitionId, contentDb.Id);
				list.Add(change);
			}
			else
			{
				ULS.SendTraceTag(6063775u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Verbose, "GetChangesForCurrentDatabase : Filtered out term set changes on partition id '{0}' because partition does not belong to db = '{1}'", change.PartitionId, contentDb.Id);
			}
		}
		ULS.SendTraceTag(6063776u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "GetChangesForCurrentDatabase : '{0}' changes out of total term set changes = '{1}' were detected as part of current db = '{2}'", list.Count, changes.Count, contentDb.Id);
		return list;
	}

	private void GetChangedWebsFromSharePoint(SPChangeToken spChangeTokenStart)
	{
		using (new SPMonitoredScope("TopicPagesConnector.GetChangedWebsFromSharePoint", 30000u))
		{
			SPChangeToken currentChangeToken = contentDb.CurrentChangeToken;
			SPChangeToken sPChangeToken = spChangeTokenStart;
			SPChangeCollection sPChangeCollection = null;
			ULS.SendTraceTag(7897862u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "GetChangedWebsFromSharePoint : currentStartToken = '{0}, lastChangeToken = '{1}', contentDb = '{2}'", sPChangeToken, currentChangeToken, contentDb.Id);
			int num = 0;
			while (sPChangeToken != currentChangeToken)
			{
				SPChangeQuery changedWebsQuery = GetChangedWebsQuery();
				changedWebsQuery.ChangeTokenStart = sPChangeToken;
				changedWebsQuery.ChangeTokenEnd = currentChangeToken;
				sPChangeCollection = contentDb.GetChanges(changedWebsQuery);
				num = checked(num + 1);
				if (sPChangeCollection == null || sPChangeCollection.Count == 0)
				{
					if (num == 1)
					{
						ULS.SendTraceTag(7897863u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "GetChangedWebsFromSharePoint : No SharePoint changes found.");
					}
					break;
				}
				foreach (SPChange item in sPChangeCollection)
				{
					if (item.ChangeType != SPChangeType.Delete)
					{
						continue;
					}
					SPChangeWeb sPChangeWeb = item as SPChangeWeb;
					if (item is SPChangeSite sPChangeSite && (!changedSitesDictionary.TryGetValue(sPChangeSite.SiteId, out var value) || value != ChangeType.Delete))
					{
						changedSitesDictionary.Add(sPChangeSite.SiteId, ChangeType.Delete);
						ULS.SendTraceTag(7897864u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "GetChangedWebsFromSharePoint : Site Id = '{0}'. db id = '{1}'. Site collection deleted.", sPChangeSite.SiteId, contentDb.Id);
						Guid? siteSubscriptionId = sPChangeSite.SiteSubscriptionId;
						if (!siteSubscriptionId.HasValue || siteSubscriptionId.Value.Equals(Guid.Empty))
						{
							ULS.SendTraceTag(8153182u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "GetChangedWebsFromSharePoint : Failed to retrieve SPChange.SiteSubscriptionId for deleted site collection. Site Id = '{0}'. db id = '{1}'. Child webs will not be marked as deleted.", sPChangeSite.SiteId, contentDb.Id);
						}
						else
						{
							siteToSiteSubscriptionMapping[sPChangeSite.SiteId] = siteSubscriptionId.Value;
						}
					}
					if (sPChangeWeb != null)
					{
						WebUniqueIdentifier webUniqueIdentifier = new WebUniqueIdentifier(sPChangeWeb.Id, item.SiteId);
						changedWebsDictionary[webUniqueIdentifier] = ChangeType.Delete;
						ULS.SendTraceTag(1680072u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "GetChangedWebsFromSharePoint : Web Id = '{0}, Site Id = '{1}'. db id = '{2}'. Web deleted.", webUniqueIdentifier.WebId, webUniqueIdentifier.SiteId, contentDb.Id);
					}
				}
				sPChangeToken = sPChangeCollection.LastChangeToken;
			}
		}
		GetWebsInDeletedSiteCollections();
		GetSecurityChangesFromSharePoint(spChangeTokenStart);
	}

	private void GetWebsInDeletedSiteCollections()
	{
		if (changedSitesDictionary == null || changedSitesDictionary.Count == 0 || !changedSitesDictionary.ContainsValue(ChangeType.Delete) || siteToSiteSubscriptionMapping == null || siteToSiteSubscriptionMapping.Count == 0)
		{
			return;
		}
		using (new SPMonitoredScope("TopicPagesConnector.GetDeletedWebsFromSiteCollection", 30000u))
		{
			foreach (MetadataWebServiceApplicationProxy proxy in MetadataWebServiceApplicationProxy.GetProxies())
			{
				if (proxy.Status != SPObjectStatus.Online)
				{
					ULS.SendTraceTag(8153183u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Monitorable, "GetWebsInDeletedSiteCollections : Skipped proxy {0} because it is not online.", proxy.Id.ToString());
					continue;
				}
				foreach (Guid key in changedSitesDictionary.Keys)
				{
					if (changedSitesDictionary[key] != ChangeType.Delete)
					{
						continue;
					}
					List<DataAccessManager.TermSetCustomProperties> allNavigationTermSets = GetAllNavigationTermSets(key, proxy);
					foreach (DataAccessManager.TermSetCustomProperties item in allNavigationTermSets)
					{
						if (item != null && item.CustomProperties != null && item.CustomProperties.TryGetValue("_Sys_Nav_AttachedWeb_WebId", out var value))
						{
							Guid webId = Guid.Parse(value);
							WebUniqueIdentifier webUniqueIdentifier = new WebUniqueIdentifier(webId, key);
							changedWebsDictionary[webUniqueIdentifier] = ChangeType.Delete;
							ULS.SendTraceTag(8153184u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "GetChangedWebsFromSharePoint : Web Id = '{0}, Site Id = '{1}'. db id = '{2}'. Web deleted, detected by GetWebsFromDeletedSiteCollections().", webUniqueIdentifier.WebId, webUniqueIdentifier.SiteId, contentDb.Id);
						}
					}
				}
			}
		}
	}

	private List<DataAccessManager.TermSetCustomProperties> GetAllNavigationTermSets(Guid siteId, MetadataWebServiceApplicationProxy taxonomyProxy)
	{
		List<DataAccessManager.TermSetCustomProperties> list = new List<DataAccessManager.TermSetCustomProperties>();
		List<DataAccessManager.TermSetCustomProperties> list2 = null;
		list2 = null;
		if (!siteToSiteSubscriptionMapping.TryGetValue(siteId, out var value))
		{
			ULS.SendTraceTag(8153185u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "GetAllNavigationTermSets : Abort. SiteSubscriptionId missing for siteId {0}", siteId);
			return list;
		}
		DataAccessManager dataAccessManager = new DataAccessManager(taxonomyProxy, value);
		int startId = 0;
		int endId = 0;
		int num = 0;
		int num2 = 0;
		do
		{
			IL_005a:
			try
			{
				using (new SPMonitoredScope("SearchAllTermSetsByProperty", 5000u))
				{
					list2 = dataAccessManager.SearchAllTermSetsByProperty("_Sys_Nav_AttachedWeb_SiteId", siteId.ToString(), 100, startId, out endId);
				}
			}
			catch (TermStoreOperationException ex)
			{
				bool flag = false;
				ULSTraceLevel level = ULSTraceLevel.Medium;
				num2 = checked(num2 + 1);
				if (num2 > 3)
				{
					level = ULSTraceLevel.Unexpected;
					flag = true;
				}
				ULS.SendTraceTag(8153186u, ULSCat.msoulscat_CMS_Publishing, level, "GetAllNavigationTermSets : SearchAllTermSetsByProperty unsuccessful due to exception {0}. Retry Count = {1}", ex, num2);
				if (flag)
				{
					throw;
				}
				goto IL_00f2;
			}
			goto IL_00fa;
			IL_00f2:
			if (num2 < 3)
			{
				goto IL_005a;
			}
			goto IL_00fa;
			IL_00fa:
			startId = endId;
			if (list2 != null && list2.Count > 0)
			{
				num = list2.Count;
				list.AddRange(list2);
			}
		}
		while (num == 100);
		ULS.SendTraceTag(8153187u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "GetAllNavigationTermSets : Obtained '{0}' navigation term sets.", list.Count);
		return list;
	}

	private void GetSecurityChangesFromSharePoint(SPChangeToken currentStartToken)
	{
		using (new SPMonitoredScope("TopicPagesConnector.GetSecurityChangesFromSharePoint", 30000u))
		{
			SPChangeToken currentChangeToken = contentDb.CurrentChangeToken;
			SPChangeCollection sPChangeCollection = null;
			int num = 0;
			while (currentStartToken != currentChangeToken)
			{
				SPChangeQuery securityChangesQuery = GetSecurityChangesQuery();
				securityChangesQuery.ChangeTokenStart = currentStartToken;
				securityChangesQuery.ChangeTokenEnd = currentChangeToken;
				sPChangeCollection = contentDb.GetChanges(securityChangesQuery);
				num = checked(num + 1);
				if (sPChangeCollection == null || sPChangeCollection.Count == 0)
				{
					if (num == 1)
					{
						ULS.SendTraceTag(7897865u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "GetSecurityChangesFromSharePoint : No security changes found.");
					}
					break;
				}
				foreach (SPChange item in sPChangeCollection)
				{
					Type type = item.GetType();
					SPChangeType changeType = item.ChangeType;
					Guid siteId = item.SiteId;
					if ((changedSitesDictionary.TryGetValue(siteId, out var value) && value == ChangeType.Delete) || (changeType != SPChangeType.AssignmentAdd && changeType != SPChangeType.AssignmentDelete && changeType != SPChangeType.MemberAdd && changeType != SPChangeType.MemberDelete && changeType != SPChangeType.RoleAdd && changeType != SPChangeType.RoleDelete && changeType != SPChangeType.RoleUpdate))
					{
						continue;
					}
					Guid webId = Guid.Empty;
					if (TryGetWebSecurityChange(item, out webId))
					{
						WebUniqueIdentifier key = new WebUniqueIdentifier(siteId, webId);
						if (!changedWebsDictionary.ContainsKey(key))
						{
							changedWebsDictionary.Add(key, ChangeType.Update);
							ULS.SendTraceTag(2478221u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "GetSecurityChangesFromSharePoint : Web Id = '{0}, Site Id = '{1}'. db id = '{2}'. Security changes detected. All furls in the web will be crawled.", webId, siteId, contentDb.Id);
						}
					}
					else
					{
						if (changedSitesDictionary.ContainsKey(siteId))
						{
							continue;
						}
						if (!(type == typeof(SPChangeGroup)) && !(type == typeof(SPChangeSecurityPolicy)))
						{
							ULS.SendTraceTag(2478223u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "GetSecurityChangesFromSharePoint : Site Id = '{0}'. db id = '{1}'. Security change of type '{2}' was detected but not processed.", siteId, contentDb.Id, type.FullName);
							continue;
						}
						changedSitesDictionary.Add(siteId, ChangeType.Update);
						ULS.SendTraceTag(2478222u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "GetSecurityChangesFromSharePoint : Site Id = '{0}'. db id = '{1}'. Group membership/security policy changes detected. All furls in the in the site collection will be crawled.", siteId, contentDb.Id);
						try
						{
							using SPSite sPSite = new SPSite(siteId);
							foreach (SPWebInfo item2 in sPSite.AllWebs.WebsInfo)
							{
								WebUniqueIdentifier key2 = new WebUniqueIdentifier(siteId, item2.Id);
								if (!changedWebsDictionary.ContainsKey(key2))
								{
									changedWebsDictionary.Add(key2, ChangeType.Update);
								}
							}
						}
						catch (SPException ex)
						{
							ULS.SendTraceTag(3536905u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.High, "GetSecurityChangesFromSharePoint : Site id = '{0}'. db id = '{1}'. Group membership/security policy changes detected but SPException occurred when trying to fetch the SPWebs in the SPSite: {2}", siteId, contentDb.Id, ex);
						}
						catch (FileNotFoundException ex2)
						{
							ULS.SendTraceTag(3536906u, ULSCat.msoulscat_CMS_Publishing, ULSTraceLevel.Medium, "GetSecurityChangesFromSharePoint : Site Id = '{0}'. db id = '{1}'. Group membership/security policy changes detected but FileNotFoundException when trying to open the SPSite: {2}", siteId, contentDb.Id, ex2);
						}
					}
				}
				currentStartToken = sPChangeCollection.LastChangeToken;
			}
		}
	}

	private static bool TryGetWebSecurityChange(SPChange change, out Guid webId)
	{
		bool result = false;
		webId = Guid.Empty;
		Type type = change.GetType();
		if (type == typeof(SPChangeWeb))
		{
			SPChangeWeb sPChangeWeb = change as SPChangeWeb;
			webId = sPChangeWeb.Id;
			result = true;
		}
		else if (type == typeof(SPChangeList))
		{
			SPChangeList sPChangeList = change as SPChangeList;
			webId = sPChangeList.WebId;
			result = true;
		}
		else if (type == typeof(SPChangeFolder))
		{
			SPChangeFolder sPChangeFolder = change as SPChangeFolder;
			webId = sPChangeFolder.WebId;
			result = true;
		}
		else if (type == typeof(SPChangeItem))
		{
			SPChangeItem sPChangeItem = change as SPChangeItem;
			webId = sPChangeItem.WebId;
			result = true;
		}
		else if (type == typeof(SPChangeFile))
		{
			SPChangeFile sPChangeFile = change as SPChangeFile;
			webId = sPChangeFile.WebId;
			result = true;
		}
		return result;
	}

	public void Dispose()
	{
		if (changedSitesDictionary != null)
		{
			changedSitesDictionary.Clear();
			changedSitesDictionary = null;
		}
		if (changedWebsDictionary != null)
		{
			changedWebsDictionary.Clear();
			changedWebsDictionary = null;
		}
		if (siteToSiteSubscriptionMapping != null)
		{
			siteToSiteSubscriptionMapping.Clear();
			siteToSiteSubscriptionMapping = null;
		}
	}
}
