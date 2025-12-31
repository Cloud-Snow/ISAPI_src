using System;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

internal abstract class SPDocumentChangeProcessingWorkItemJob : SPWorkItemJobDefinition
{
	[Persisted]
	private long m_fetchLimit = 50L;

	[Persisted]
	private int m_workitemRunTime = 1;

	[Persisted]
	private int m_workitemReQueueInterval = 5;

	private ISPFileSystemEnumeratorFactory m_fileSystemEnumeratorFactory = new SPFileSystemEnumeratorFactory();

	public long FetchLimit
	{
		get
		{
			return m_fetchLimit;
		}
		set
		{
			m_fetchLimit = value;
		}
	}

	public int WorkItemRunTime
	{
		get
		{
			return m_workitemRunTime;
		}
		set
		{
			m_workitemRunTime = value;
		}
	}

	public int WorkItemRequeueInterval
	{
		get
		{
			return m_workitemReQueueInterval;
		}
		set
		{
			m_workitemReQueueInterval = value;
		}
	}

	protected SPDocumentChangeProcessingWorkItemJob()
	{
	}

	protected SPDocumentChangeProcessingWorkItemJob(string name, SPWebApplication webApp, SPJobLockType jobLockType)
		: base(name, webApp, jobLockType)
	{
	}

	protected SPDocumentChangeProcessingWorkItemJob(ISPFileSystemEnumeratorFactory fileSystemEnumeratorFactory)
	{
		m_fileSystemEnumeratorFactory = fileSystemEnumeratorFactory;
	}

	protected virtual bool IsEnabled(SPContentDatabase database)
	{
		return true;
	}

	protected abstract void Process(SPContentDatabase database, SPFileSystemEnumerator.SPFileSlimToProcess file, SPDocumentChangeProcessingWorkItemPayload payload, ref SPSite cachedSite, ref SPWeb cachedWeb);

	protected abstract ISPFileSystemEnumeratorHost GetFileSystemEnumeratorHost(SPDocumentChangeProcessingWorkItemPayload payload);

	protected abstract SPDocumentChangeProcessingWorkItemPayload ParseTextPayload(string textPayload);

	protected abstract string SerializeWorkItemState(SPDocumentChangeProcessingWorkItemPayload payload, ISPFileSystemEnumerator enumerator);

	protected override bool ProcessWorkItem(SPContentDatabase contentDatabase, SPWorkItemCollection workItems, SPWorkItem workItem, SPJobState jobState)
	{
		return ProcessWorkItemInternal(contentDatabase, workItems, workItem);
	}

	internal bool ProcessWorkItemInternal(SPContentDatabase contentDatabase, SPWorkItemCollection workItems, SPWorkItem workItem)
	{
		using (new SPMonitoredScope(GetType().FullName + ".ProcessWorkItem"))
		{
			ULS.SendTraceTag(7120145u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "SPFilePostProcessWorkItem: Processing workitem with [WorkItemId:{0}] [DocId:{1}] [SiteId:{2}] [WebId:{3}] [DeliveryDate:{4}] [DelayInProcessingMinutes:{5}].", workItem.Id, workItem.ItemGuid, workItem.SiteId, workItem.WebId, workItem.DeliveryDate, (DateTime.UtcNow - workItem.DeliveryDate).TotalMinutes);
			if (!IsEnabled(contentDatabase))
			{
				ULS.SendTraceTag(7120146u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "SPFilePostProcessWorkItem: Job is disabled. Completed processing work item [WorkItemId:{0}] [DocId:{1}] [SiteId:{2}]. Deleting workitem.", workItem.Id, workItem.ItemGuid, workItem.SiteId);
				workItem.Delete();
				return true;
			}
			SPDocumentChangeProcessingWorkItemPayload sPDocumentChangeProcessingWorkItemPayload = null;
			try
			{
				sPDocumentChangeProcessingWorkItemPayload = ParseTextPayload(workItem.TextPayload);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(7374294u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.High, "Payload parsing failed with exception - {0}. TextPayload - {1}", ex.ToString(), workItem.TextPayload);
				throw;
			}
			if (sPDocumentChangeProcessingWorkItemPayload == null)
			{
				ULS.SendTraceTag(7374295u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.High, "payload object cannot be null");
				throw new NotSupportedException();
			}
			ULS.SendTraceTag(7374296u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "Payload Information - " + sPDocumentChangeProcessingWorkItemPayload.ToString());
			ISPFileSystemEnumerator iSPFileSystemEnumerator = null;
			ISPFileSystemEnumeratorHost fileSystemEnumeratorHost = GetFileSystemEnumeratorHost(sPDocumentChangeProcessingWorkItemPayload);
			iSPFileSystemEnumerator = ((sPDocumentChangeProcessingWorkItemPayload.EnumerationStateNode != null) ? m_fileSystemEnumeratorFactory.Create(fileSystemEnumeratorHost, contentDatabase, sPDocumentChangeProcessingWorkItemPayload.EnumerationStateNode) : m_fileSystemEnumeratorFactory.Create(fileSystemEnumeratorHost, contentDatabase, workItem.SiteId, workItem.WebId, workItem.ItemGuid, sPDocumentChangeProcessingWorkItemPayload.FileLevel, sPDocumentChangeProcessingWorkItemPayload.IsFolder));
			DateTime now = DateTime.Now;
			SPSite oldSite = null;
			SPWeb oldWeb = null;
			try
			{
				while (iSPFileSystemEnumerator.MoveNext() && CanProcessMoreFiles(now))
				{
					SPFileSystemEnumerator.SPFileSlimToProcess current = iSPFileSystemEnumerator.Current;
					try
					{
						ULS.SendTraceTag(7120147u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "SPFilePostProcessWorkItem: Starting to process the file [WorkItemId:{0}] [DocId:{1}] [SiteId:{2}] [Level:{3}].", workItem.Id, current.DocId, current.SiteId, current.Level);
						SPSite cachedSite = oldSite;
						SPWeb cachedWeb = oldWeb;
						try
						{
							using (new SPMonitoredScope(GetType().Name + ".Process"))
							{
								Process(contentDatabase, current, sPDocumentChangeProcessingWorkItemPayload, ref cachedSite, ref cachedWeb);
							}
						}
						finally
						{
							UpdateWebCache(ref oldSite, ref oldWeb, cachedSite, cachedWeb);
						}
						ULS.SendTraceTag(7120148u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "SPFilePostProcessWorkItem: Finished processing the file [WorkItemId:{0}] [DocId:{1}] [SiteId:{2}] [Level:{3}].", workItem.Id, current.DocId, current.SiteId, current.Level);
					}
					catch (Exception ex2)
					{
						ULS.SendTraceTag(7120149u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "SPFilePostProcessWorkItem: Failed processing the file [WorkItemId:{0}] [DocId:{1}] [SiteId:{2}] [Level:{3}]. Ignore and continue. Exception - {4}.", workItem.Id, current.DocId, workItem.SiteId, current.Level, ex2.ToString());
					}
				}
			}
			finally
			{
				UpdateWebCache(ref oldSite, ref oldWeb, null, null);
			}
			if (iSPFileSystemEnumerator.Current != null)
			{
				string textPayload = SerializeWorkItemState(sPDocumentChangeProcessingWorkItemPayload, iSPFileSystemEnumerator);
				ULS.SendTraceTag(7120150u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "SPFilePostProcessWorkItem: Has more work to do, but ran out of time. Scheduling work item [WorkItemId:{0}] [DocId:{1}] [SiteId:{2}] to be redelivered after [Delay:{3} minutes] .", workItem.Id, workItem.ItemGuid, workItem.SiteId, WorkItemRequeueInterval);
				workItems.UpdateWorkItem(workItem.Id, DateTime.UtcNow.AddMinutes(WorkItemRequeueInterval), null, textPayload);
			}
			else
			{
				ULS.SendTraceTag(7120151u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "SPFilePostProcessWorkItem: Completed processing work item [WorkItemId:{0}] [DocId:{1}] [SiteId:{2}]. Deleting workitem.", workItem.Id, workItem.ItemGuid, workItem.SiteId);
				workItem.Delete();
			}
			return true;
		}
	}

	private bool CanProcessMoreFiles(DateTime startTime)
	{
		return (DateTime.Now - startTime).TotalMinutes < (double)WorkItemRunTime;
	}

	private void UpdateWebCache(ref SPSite oldSite, ref SPWeb oldWeb, SPSite newSite, SPWeb newWeb)
	{
		if (!IsEqual(oldWeb, newWeb))
		{
			if (oldWeb != null)
			{
				ULS.SendTraceTag(7120152u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Verbose, "SPFilePostProcessWorkItem: Disposing web with Id={0} and SiteId={1}.", oldWeb.ID, oldWeb.Site.ID);
				oldWeb.Dispose();
			}
			oldWeb = newWeb;
		}
		if (!IsEqual(oldSite, newSite))
		{
			if (oldSite != null)
			{
				ULS.SendTraceTag(7120153u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Verbose, "SPFilePostProcessWorkItem: Disposing site with Id={0}.", oldSite.ID);
				oldSite.Dispose();
			}
			oldSite = newSite;
		}
	}

	private static bool IsEqual(SPSite site1, SPSite site2)
	{
		if (site1 == null && site2 == null)
		{
			return true;
		}
		if (site1 != null && site2 != null)
		{
			return site1.ID == site2.ID;
		}
		return false;
	}

	private static bool IsEqual(SPWeb web1, SPWeb web2)
	{
		if (web1 == null && web2 == null)
		{
			return true;
		}
		if (web1 != null && web2 != null)
		{
			if (web1.ID == web2.ID)
			{
				return web1.Site.ID == web2.Site.ID;
			}
			return false;
		}
		return false;
	}
}
