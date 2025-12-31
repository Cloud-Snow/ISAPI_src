using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Utilities;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class TimerJobUtility : ContentIterator
{
	public delegate void ProcessWorkItemWithState(SPWorkItem wi, WorkItemTimerJobState timerJobstate);

	public delegate bool ProcessWorkItemError(SPWorkItem wi, Exception exception);

	internal delegate T CreateNewJobDefinition<T>(SPWebApplication webApp);

	private const string LastSitePathKey = "LastSitePath";

	private const string CurrentSiteIdKey = "CurrentSiteId";

	private const string LastWebPathKey = "LastWebPath";

	private const string CurrentWebIdKey = "CurrentWebId";

	private const string LastListPathKey = "LastListPath";

	private const string CurrentListIdKey = "CurrentListId";

	private const string LastListItemsBatchPagingInfoKey = "LastListItemsBatchPagingInfoKey";

	private const string LastWorkItemKey = "LastWorkItemId";

	private SPJobState m_jobState;

	private IterationGranularity m_cancellationGranularity = IterationGranularity.SiteCollection;

	private IterationGranularity m_resumeGranularity = IterationGranularity.SiteCollection;

	private bool m_fDisableEventFiring;

	private bool m_fCanSupportResumeUnderneathSite;

	public SPJobState JobState => m_jobState;

	public IterationGranularity CancellationGranularity
	{
		get
		{
			return m_cancellationGranularity;
		}
		set
		{
			m_cancellationGranularity = value;
		}
	}

	public IterationGranularity ResumeGranularity
	{
		get
		{
			return m_resumeGranularity;
		}
		set
		{
			m_resumeGranularity = value;
		}
	}

	public bool DisableEventFiring
	{
		get
		{
			return m_fDisableEventFiring;
		}
		set
		{
			m_fDisableEventFiring = value;
		}
	}

	public TimerJobUtility(string name, SPJobState jobState)
		: base(name)
	{
		m_jobState = jobState;
	}

	public static void ValidateLockType(SPJobLockType lockType)
	{
		if (lockType != SPJobLockType.ContentDatabase && lockType != SPJobLockType.Job)
		{
			throw new InvalidOperationException();
		}
	}

	public void ExecuteTimerJob(SPJobDefinition jobdef, Guid targetInstanceId, SitesProcessor sitesProcessor)
	{
		if (jobdef == null)
		{
			throw new ArgumentNullException("jobdef");
		}
		ValidateLockType(jobdef.LockType);
		if (sitesProcessor == null)
		{
			throw new ArgumentNullException("sitesProcessor");
		}
		using (DisableEventFiring ? EventReceiverUtility.GetDisabledEventFiringScope() : null)
		{
			if (jobdef.LockType == SPJobLockType.ContentDatabase)
			{
				SPWebApplication sPWebApplication = jobdef.Parent as SPWebApplication;
				SPContentDatabase sPContentDatabase = sPWebApplication.ContentDatabases[targetInstanceId];
				sitesProcessor(sPContentDatabase.Sites);
			}
			else
			{
				ExecuteSitesProcessingDirect(sitesProcessor);
			}
		}
	}

	public void ProcessSite(SPSite site, SiteProcessor siteProcessor)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		if (siteProcessor == null)
		{
			throw new ArgumentNullException("siteProcessor");
		}
		IDisposable disposable = (DisableEventFiring ? EventReceiverUtility.GetDisabledEventFiringScope() : null);
		try
		{
			m_fCanSupportResumeUnderneathSite = true;
			string text = site.ServerRelativeUrl;
			if (!string.IsNullOrEmpty(text))
			{
				text = text.Substring(1);
			}
			using (new SPMonitoredScope(GetMonitoredScopeName("site", text)))
			{
				siteProcessor(site);
				OnProcessedSite(site, text);
			}
		}
		finally
		{
			m_fCanSupportResumeUnderneathSite = false;
			disposable?.Dispose();
		}
	}

	protected override bool ShouldCancelCore(IterationGranularity granularity)
	{
		if (base.ShouldCancelCore(granularity))
		{
			return true;
		}
		if (JobState == null)
		{
			return false;
		}
		if (granularity >= CancellationGranularity)
		{
			return JobState.ShouldStop;
		}
		return false;
	}

	private void ClearWebState()
	{
		ClearListState();
		JobState.Remove("CurrentSiteId");
		JobState.Remove("LastWebPath");
	}

	private void ClearListState()
	{
		ClearListItemsBatchState();
		JobState.Remove("CurrentWebId");
		JobState.Remove("LastListPath");
	}

	private void ClearListItemsBatchState()
	{
		JobState.Remove("CurrentListId");
		JobState.Remove("LastListItemsBatchPagingInfoKey");
	}

	protected override void ResumeProcessSites(SPSiteCollection sites, out string[] siteNames, out int cSites, out int iSite)
	{
		base.ResumeProcessSites(sites, out siteNames, out cSites, out iSite);
		checked
		{
			if (ResumeGranularity <= IterationGranularity.SiteCollection && JobState != null && JobState["LastSitePath"] is string t && siteNames != null && cSites > 0)
			{
				iSite = SPUtility.BinarySearchWithFallback(siteNames, t, StringComparer.OrdinalIgnoreCase, out var found);
				if (found)
				{
					iSite++;
				}
			}
		}
	}

	protected override void OnProcessedSite(SPSite site, string strSiteName)
	{
		base.OnProcessedSite(site, strSiteName);
		if (ResumeGranularity <= IterationGranularity.SiteCollection && JobState != null && !base.Cancelled)
		{
			ClearWebState();
			JobState["LastSitePath"] = strSiteName;
		}
	}

	protected override void ResumeProcessWebs(string strSiteId, SPWebCollection webs, out string[] webNames, out int cWebs, out int iWeb)
	{
		base.ResumeProcessWebs(strSiteId, webs, out webNames, out cWebs, out iWeb);
		if (ResumeGranularity > IterationGranularity.Web || JobState == null)
		{
			return;
		}
		string value = JobState["CurrentSiteId"] as string;
		if (!strSiteId.Equals(value, StringComparison.OrdinalIgnoreCase))
		{
			ClearWebState();
		}
		checked
		{
			if (JobState["LastWebPath"] is string t && webNames != null && cWebs > 0)
			{
				iWeb = SPUtility.BinarySearchWithFallback(webNames, t, StringComparer.OrdinalIgnoreCase, out var found);
				if (found)
				{
					iWeb++;
				}
			}
		}
	}

	protected override void OnProcessedWeb(string strSiteId, SPWeb web, string strWebName)
	{
		base.OnProcessedWeb(strSiteId, web, strWebName);
		if (ResumeGranularity <= IterationGranularity.Web && JobState != null)
		{
			ULS.ShipAssertTag(1668969271u, ULSCat.msoulscat_OSRV_General, m_fCanSupportResumeUnderneathSite);
			if (!base.Cancelled)
			{
				ClearListState();
				JobState["LastWebPath"] = strWebName;
			}
			JobState["CurrentSiteId"] = strSiteId;
		}
	}

	protected override void ResumeProcessLists(string strWebId, SPListCollection lists, out string[] listNames, out int cLists, out int iList)
	{
		base.ResumeProcessLists(strWebId, lists, out listNames, out cLists, out iList);
		if (ResumeGranularity > IterationGranularity.List || JobState == null)
		{
			return;
		}
		int num = 0;
		listNames = new string[cLists];
		checked
		{
			foreach (SPList list in lists)
			{
				listNames[num] = list.ID.ToString();
				num++;
			}
			Array.Sort(listNames, StringComparer.OrdinalIgnoreCase);
			string value = JobState["CurrentWebId"] as string;
			if (!strWebId.Equals(value, StringComparison.OrdinalIgnoreCase))
			{
				ClearListState();
			}
			string text = JobState["LastListPath"] as string;
			if (!string.IsNullOrEmpty(text) && cLists > 0)
			{
				iList = SPUtility.BinarySearchWithFallback(listNames, text, StringComparer.OrdinalIgnoreCase, out var found);
				if (found)
				{
					iList++;
				}
			}
		}
	}

	protected override void OnProcessedList(string strWebId, SPList list, string strListTitle, string strListName)
	{
		base.OnProcessedList(strWebId, list, strListTitle, strListName);
		if (ResumeGranularity <= IterationGranularity.List && JobState != null)
		{
			ULS.ShipAssertTag(1668969272u, ULSCat.msoulscat_OSRV_General, m_fCanSupportResumeUnderneathSite);
			if (!base.Cancelled)
			{
				ClearListItemsBatchState();
				JobState["LastListPath"] = strListName;
			}
		}
		JobState["CurrentWebId"] = strWebId;
	}

	protected override void ResumeProcessListItemsBatch(string strListId, out string strPagingInfo)
	{
		base.ResumeProcessListItemsBatch(strListId, out strPagingInfo);
		if (ResumeGranularity <= IterationGranularity.Item && JobState != null)
		{
			string value = JobState["CurrentListId"] as string;
			if (!strListId.Equals(value, StringComparison.OrdinalIgnoreCase))
			{
				ClearListItemsBatchState();
			}
			strPagingInfo = JobState["LastListItemsBatchPagingInfoKey"] as string;
		}
	}

	protected override void OnProcessedListItemsBatch(string strListId, SPListItemCollection items, int batchNo, int batchItemCount)
	{
		base.OnProcessedListItemsBatch(strListId, items, batchNo, batchItemCount);
		if (ResumeGranularity <= IterationGranularity.Item && JobState != null)
		{
			if (!base.Cancelled && items.ListItemCollectionPosition != null)
			{
				JobState["LastListItemsBatchPagingInfoKey"] = items.ListItemCollectionPosition.PagingInfo;
			}
			JobState["CurrentListId"] = strListId;
		}
	}

	public bool ProcessWorkItem(SPWorkItemCollection workItems, SPWorkItem wi, WorkItemTimerJobState timerJobState, ProcessWorkItemWithState processor)
	{
		return ProcessWorkItem(workItems, wi, timerJobState, processor, null);
	}

	public bool ProcessWorkItem(SPWorkItemCollection workItems, SPWorkItem wi, WorkItemTimerJobState timerJobState, ProcessWorkItemWithState processor, ProcessWorkItemError errorProcessor)
	{
		if (wi == null)
		{
			return true;
		}
		if (workItems == null)
		{
			throw new ArgumentNullException("workItems");
		}
		if (timerJobState == null)
		{
			throw new ArgumentNullException("timerJobState");
		}
		if (processor == null)
		{
			throw new ArgumentNullException("processor");
		}
		string text = JobState["LastWorkItemId"] as string;
		if (!string.IsNullOrEmpty(text))
		{
			Guid guid = new Guid(text);
			if (wi.Id != guid)
			{
				JobState.Clear();
			}
		}
		JobState["LastWorkItemId"] = wi.Id.ToString("B");
		if (ShouldCancel(IterationGranularity.SiteCollection))
		{
			return false;
		}
		bool deleteWorkItem = false;
		MonitoredScopeWrapper monitoredScopeWrapper = new MonitoredScopeWrapper(base.Name);
		monitoredScopeWrapper.RunWithMonitoredScope(delegate
		{
			try
			{
				timerJobState.OnNextWorkItem(wi);
				processor(wi, timerJobState);
				deleteWorkItem = !base.Cancelled;
			}
			catch (Exception ex)
			{
				if (errorProcessor != null)
				{
					ULS.SendTraceTag(4485603u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Unexpected, "{0} - Failed to process a work item. Calling into the error handler. Error:\n{1}", base.Name, ex.ToString());
					deleteWorkItem = !errorProcessor(wi, ex);
				}
				else
				{
					ULS.SendTraceTag(1148229u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Unexpected, "{0} - Failed to process a work item. This work item will not be retried. Error:\n{1}", base.Name, ex.ToString());
					deleteWorkItem = true;
				}
			}
			finally
			{
				if (base.Cancelled)
				{
					ULS.SendTraceTag(1651863861u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.High, "{0} - Cancelled while processing a work item. This work item will resume processing later.", base.Name);
				}
				else if (deleteWorkItem)
				{
					ULS.SendTraceTag(1148230u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Verbose, "{0} - Removing a processed work item.", base.Name);
					SPWorkItemCollection sPWorkItemCollection = workItems.SubCollection(timerJobState.Site, timerJobState.Web, 0u, checked((uint)workItems.Count));
					sPWorkItemCollection.DeleteWorkItem(wi.Id);
				}
				else
				{
					ULS.SendTraceTag(4485632u, ULSCat.msoulscat_OSRV_General, ULSTraceLevel.Medium, "{0} - Reverting work item.", base.Name);
				}
			}
		});
		return !base.Cancelled;
	}

	internal static T EnsureJobDefinitionSchedule<T>(SPWebApplication webApp, string strJobName, CreateNewJobDefinition<T> createNewCode, string strSchedule, bool fSetSchedule) where T : SPJobDefinition
	{
		if (webApp == null)
		{
			throw new ArgumentNullException("webApp");
		}
		if (string.IsNullOrEmpty(strJobName))
		{
			throw new ArgumentNullException("strJobName");
		}
		T val = webApp.JobDefinitions.GetValue<T>(strJobName);
		if (val == null)
		{
			val = createNewCode(webApp);
			SPSchedule schedule = SPSchedule.FromString(strSchedule);
			val.Schedule = schedule;
			val.Update();
		}
		else if (fSetSchedule)
		{
			SPSchedule schedule2 = SPSchedule.FromString(strSchedule);
			val.Schedule = schedule2;
			val.Update();
		}
		return val;
	}

	internal static T EnsureJobDefinitionSchedule<T>(SPService service, string strJobName, Func<SPService, T> createNewCode, string strSchedule, bool fSetSchedule) where T : SPJobDefinition
	{
		if (service == null)
		{
			throw new ArgumentNullException("service");
		}
		if (string.IsNullOrEmpty(strJobName))
		{
			throw new ArgumentNullException("strJobName");
		}
		T val = service.JobDefinitions.GetValue<T>(strJobName);
		if (val == null)
		{
			val = createNewCode(service);
			SPSchedule schedule = SPSchedule.FromString(strSchedule);
			val.Schedule = schedule;
			val.Update();
		}
		else if (fSetSchedule)
		{
			SPSchedule schedule2 = SPSchedule.FromString(strSchedule);
			val.Schedule = schedule2;
			val.Update();
		}
		return val;
	}

	internal static void RemoveJobDefinition<T>(SPWebApplication webApp, string strJobName) where T : SPJobDefinition
	{
		if (webApp == null)
		{
			throw new ArgumentNullException("webApp");
		}
		T value = webApp.JobDefinitions.GetValue<T>(strJobName);
		if (value != null)
		{
			value.Delete();
		}
	}
}
