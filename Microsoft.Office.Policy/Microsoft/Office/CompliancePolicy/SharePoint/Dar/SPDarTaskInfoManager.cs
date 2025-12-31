using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using Microsoft.Office.CompliancePolicy.Dar;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.CompliancePolicy.SharePoint.Dar;

public class SPDarTaskInfoManager
{
	private Dictionary<string, SPTenantDarTaskInfo> darTaskInfoCache;

	private SPContentDatabase contentDatabase;

	private object lockObject = new object();

	public SPDarTaskInfoManager(SPContentDatabase contentDatabase)
	{
		if (contentDatabase == null)
		{
			throw new ArgumentNullException("contentDatabase");
		}
		this.contentDatabase = contentDatabase;
	}

	public SPTenantDarTaskInfo Get(string tenantId, DarTaskCategory taskCategory)
	{
		EnsureCache(taskCategory);
		if (darTaskInfoCache.ContainsKey(tenantId))
		{
			return darTaskInfoCache[tenantId];
		}
		return null;
	}

	public List<SPTenantDarTaskInfo> GetAll(DarTaskCategory taskCategory)
	{
		EnsureCache(taskCategory);
		SortedDictionary<DateTime, SPTenantDarTaskInfo> sortedDictionary = new SortedDictionary<DateTime, SPTenantDarTaskInfo>();
		foreach (string key in darTaskInfoCache.Keys)
		{
			SPTenantDarTaskInfo sPTenantDarTaskInfo = darTaskInfoCache[key];
			if (sPTenantDarTaskInfo.TaskCountTotal != 0)
			{
				while (sortedDictionary.ContainsKey(sPTenantDarTaskInfo.EarliestQueuedTime))
				{
					sPTenantDarTaskInfo.EarliestQueuedTime = sPTenantDarTaskInfo.EarliestQueuedTime.AddTicks(1L);
				}
				sortedDictionary.Add(sPTenantDarTaskInfo.EarliestQueuedTime, sPTenantDarTaskInfo);
			}
		}
		return sortedDictionary.Values.OrderBy((SPTenantDarTaskInfo c) => c.UsageIndex).ThenBy((SPTenantDarTaskInfo c1) => c1.EarliestQueuedTime).ToList();
	}

	public void UpdateCache(SPTenantDarTaskInfo taskInfo)
	{
		if (taskInfo == null)
		{
			throw new ArgumentNullException("taskInfo");
		}
		if (darTaskInfoCache == null)
		{
			darTaskInfoCache = new Dictionary<string, SPTenantDarTaskInfo>();
		}
		darTaskInfoCache[taskInfo.TenantId] = taskInfo;
	}

	private void EnsureCache(DarTaskCategory taskCategory)
	{
		if (darTaskInfoCache != null)
		{
			return;
		}
		lock (lockObject)
		{
			if (darTaskInfoCache == null)
			{
				LoadAll(taskCategory);
			}
		}
	}

	private void LoadAll(DarTaskCategory taskCategory)
	{
		darTaskInfoCache = new Dictionary<string, SPTenantDarTaskInfo>();
		using (new SPMonitoredScope("SPDarTaskInfoManager-LoadAll"))
		{
			Dictionary<Guid, Guid> dictionary = null;
			using (new SPMonitoredScope("SPDarTaskInfoManager-LoadAll-GetWorkItems"))
			{
				dictionary = GetWorkItems();
				ULS.SendTraceTag(9187392u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "SPDarTaskInfoManager-LoadAll(Initial load): Loaded {0} work items from SPContentDatabase [Id={1}, Name={2}].", dictionary.Count, contentDatabase.Id, contentDatabase.Name);
			}
			SPWorkItemCollection sPWorkItemCollection = new SPWorkItemCollection(contentDatabase, SPComplianceConstants.DarTaskInfoWorkItemType);
			foreach (Guid key in dictionary.Keys)
			{
				Guid guid = dictionary[key];
				try
				{
					using (new SPMonitoredScope("SPDarTaskInfoManager-LoadAll-ProcessSite:" + guid))
					{
						using SPSite sPSite = new SPSite(guid, SPUserToken.SystemAccount);
						using SPDarTaskStore sPDarTaskStore = new SPDarTaskStore(sPSite.OpenWeb());
						try
						{
							sPDarTaskStore.ResetUnfinishedTaskStatus();
							SPTenantDarTaskInfo tenantDarTaskInfo = sPDarTaskStore.GetTenantDarTaskInfo(taskCategory);
							if (tenantDarTaskInfo.TaskCountTotal == 0)
							{
								ULS.SendTraceTag(5834656u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Deleting WorkItem since Number of tasks is 0. WorkItem Id: {0}. PolicyCenter SiteId: {1}", key, sPSite.ID);
								sPWorkItemCollection.DeleteWorkItem(key);
							}
							UpdateCache(tenantDarTaskInfo);
							ULS.SendTraceTag(5834657u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Verbose, "Adding DarTaskInfo for PolicyCenter SiteId: {0}.", sPSite.ID);
						}
						catch (Exception ex)
						{
							ULS.SendTraceTag(5834658u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Unexpected, "Exception when trying to get Dar Task Info. PolicyCenter SiteId: {0} Exception: {1}.", sPSite.ID, ex);
						}
					}
				}
				catch (FileNotFoundException ex2)
				{
					ULS.SendTraceTag(5834659u, ULSCat.msoulscat_DLC_Policy, ULSTraceLevel.Medium, "Deleting WorkItem since Site cannot be instantiated. WorkItemId:{0}. PolicyCenter SiteId: {1}. Exception: {2} ", key, dictionary[key], ex2);
					sPWorkItemCollection.DeleteWorkItem(key);
				}
			}
		}
	}

	private Dictionary<Guid, Guid> GetWorkItems()
	{
		Dictionary<Guid, Guid> dictionary = new Dictionary<Guid, Guid>();
		SPWorkItemCollection sPWorkItemCollection = new SPWorkItemCollection(contentDatabase, SPComplianceConstants.DarTaskInfoWorkItemType);
		sPWorkItemCollection.GetAllWorkItems = true;
		contentDatabase.GetWorkItems(sPWorkItemCollection, out var _, out var _, out var _);
		if (sPWorkItemCollection.Count > 0)
		{
			foreach (SPWorkItem item in sPWorkItemCollection)
			{
				dictionary.Add(item.Id, item.SiteId);
			}
			sPWorkItemCollection.RevertAllInProgressWorkItems(contentDatabase, SPComplianceConstants.DarTaskInfoWorkItemType);
			foreach (Guid key in dictionary.Keys)
			{
				sPWorkItemCollection.UpdateWorkItem(key, DateTime.UtcNow, null, null);
			}
		}
		return dictionary;
	}
}
