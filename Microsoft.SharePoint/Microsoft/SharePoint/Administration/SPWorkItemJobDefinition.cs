using System;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Administration;

/// <summary>Serves as the base class for deriving definitions of work-item timer jobs. This class works with the timer job (<see cref="T:Microsoft.SharePoint.Administration.SPTimerService" />) to process work items (<see cref="T:Microsoft.SharePoint.SPWorkItem" />).</summary>
[Guid("611573DB-FDED-471e-9249-D899956FBD3F")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPWorkItemJobDefinition : SPPausableJobDefinition
{
	private bool m_obsoleteProcessWorkItemsOverriden;

	/// <summary>Gets an integer specifying the limit imposed on the batch size of the work-item collection.</summary>
	/// <returns>Returns the <see cref="P:Microsoft.SharePoint.Administration.SPWebService.ContentService.WorkItemEventDeliveryBatchSize" /> (<see cref="P:Microsoft.SharePoint.Administration.SPWebService.ContentService" />) for the work item collection.</returns>
	public virtual int BatchFetchLimit => SPWebService.ContentService.WorkItemEventDeliveryBatchSize;

	/// <summary>Gets a Boolean that specifies whether to automatically delete a work item (<see cref="T:Microsoft.SharePoint.SPWorkItem" /> object) from the processing queue when an exception occurs when attempting to process that work item.</summary>
	/// <returns>Returns true when automatically deleting work items when an exception occurs; otherwise, returns false. The default value is true.Returns true if the default exception handler receives an unhandled exception and you want the respective event to be deleted automatically from the in-progress work items; otherwise, returns false. The default value is true.</returns>
	public virtual bool AutoDeleteWorkItemWhenException => true;

	/// <summary>Instantiates a nonparameterized instance of the <see cref="T:Microsoft.SharePoint.Administration.SPWorkItemJobDefinition" /> class.</summary>
	public SPWorkItemJobDefinition()
	{
	}

	/// <summary>Instantiates a new instance of the <see cref="T:Microsoft.SharePoint.Administration.SPWorkItemJobDefinition" /> class that specifies the name of the work-item job definition, associated Web application, hosting server, and processing lock type.</summary>
	/// <param name="name">Name of the <see cref="T:Microsoft.SharePoint.Administration.SPWorkItemJobDefinition" /> instance.</param>
	/// <param name="webApplication">The <see cref="T:Microsoft.SharePoint.Administration.SPWebApplication" /> instance for which work items are being processed.</param>
	/// <param name="server">The <see cref="T:Microsoft.SharePoint.Administration.SPServer" /> instance for from which work items are being fetched.</param>
	/// <param name="lockType">The <see cref="T:Microsoft.SharePoint.Administration.SPJobLockType" /> applied to the work-item processing</param>
	[Obsolete("Use the simplified SPWorkItemJobDefinition constructor", false)]
	public SPWorkItemJobDefinition(string name, SPWebApplication webApplication, SPServer server, SPJobLockType lockType)
		: base(name, webApplication, null, SPJobLockType.ContentDatabase)
	{
	}

	[Obsolete("Use the simplified SPWorkItemJobDefinition constructor", false)]
	public SPWorkItemJobDefinition(string name, SPService service, SPServer server, SPJobLockType lockType)
		: base(name, service, null, SPJobLockType.None)
	{
	}

	protected SPWorkItemJobDefinition(string name, SPWebApplication webApplication)
		: base(name, webApplication, null, SPJobLockType.ContentDatabase)
	{
	}

	protected SPWorkItemJobDefinition(string name, SPWebApplication webApplication, SPJobLockType lockType)
		: base(name, webApplication, null, lockType)
	{
	}

	internal SPWorkItemJobDefinition(string name, SPService service)
		: base(name, service, null, SPJobLockType.None)
	{
	}

	public override void Execute(SPJobState jobState)
	{
		SPWebApplication sPWebApplication = base.Parent as SPWebApplication;
		if (sPWebApplication != null && base.LockType == SPJobLockType.ContentDatabase)
		{
			SPContentDatabase db = sPWebApplication.ContentDatabases[jobState.TargetInstanceId];
			HandleOneContentDatabase(db, jobState);
		}
		else
		{
			if (base.LockType != SPJobLockType.None)
			{
				return;
			}
			bool flag;
			do
			{
				flag = false;
				foreach (SPWebApplication webApplication in SPWebService.ContentService.WebApplications)
				{
					foreach (SPContentDatabase contentDatabase in webApplication.ContentDatabases)
					{
						if (SPContentDatabaseLockManager.CanProcessContentDatabase(contentDatabase))
						{
							if (jobState.ShouldStop)
							{
								flag = false;
								break;
							}
							flag |= HandleOneContentDatabase(contentDatabase, jobState);
						}
					}
				}
			}
			while (flag);
		}
	}

	private bool HandleOneContentDatabase(SPContentDatabase db, SPJobState jobState)
	{
		bool continueProcessing = false;
		if (!SPContentDatabaseLockManager.CanProcessContentDatabase(db))
		{
			ULS.SendTraceTag(4511684u, ULSCat.msoulscat_WSS_Timer, ULSTraceLevel.High, "Skipping work item processing for [{0}] [{1}] because CanProcessContentDatabase is false.", db, db.Id);
		}
		else
		{
			try
			{
				SPWorkItemCollection workItems = GetWorkItems(db, WorkItemType());
				workItems.ProcessingBatchSize = BatchFetchLimit;
				workItems.ProcessingThrottle = 0;
				if (workItems.Count > 0)
				{
					continueProcessing = true;
					try
					{
						m_obsoleteProcessWorkItemsOverriden = true;
						if (base.LockType == SPJobLockType.None)
						{
							ProcessWorkItems(db, workItems, ref continueProcessing);
						}
						else
						{
							ProcessWorkItems(db, workItems);
						}
						if (!m_obsoleteProcessWorkItemsOverriden)
						{
							continueProcessing = ProcessWorkItems(db, workItems, jobState);
						}
					}
					catch (Exception ex)
					{
						continueProcessing = false;
						if (AutoDeleteWorkItemWhenException)
						{
							try
							{
								SPWorkItem sPWorkItem = workItems[workItems.PotentialErrorIndex];
								sPWorkItem.Delete();
								ULS.SendTraceTag(946758455u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "TimerJob WorkItem Processing: auto delete workitem Id({0}) that had the following exception.", sPWorkItem.Id.ToString());
							}
							catch
							{
							}
						}
						ULS.SendTraceTag(6354848u, ULSCat.msoulscat_WSS_Timer, ULSTraceLevel.Medium, "TimerJob WorkItem Processing: Exception processing workitems of type [{0}]. DB: [{1}], Error: {2}", WorkItemType(), db.Name, ex.ToString());
						throw;
					}
					finally
					{
						if (workItems.RevertAllInProgressWorkItems(db, WorkItemType()))
						{
							continueProcessing = false;
						}
					}
				}
			}
			catch (Exception ex2)
			{
				continueProcessing = false;
				ULS.SendTraceTag(946758456u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Verbose, "TimerJob WorkItem Processing exception: {0}", ex2.ToString());
			}
		}
		return continueProcessing;
	}

	/// <summary>Returns a globally unique identifier (GUID) that identifies the type of a specified work item (<see cref="T:Microsoft.SharePoint.SPWorkItem" />) or work-item batch.</summary>
	/// <returns>Returns a GUID that specifies the type (<see cref="P:Microsoft.SharePoint.SPWorkItem.Type" />) of a specified work item (<see cref="T:Microsoft.SharePoint.SPWorkItem" />)</returns>
	public virtual Guid WorkItemType()
	{
		throw new InvalidOperationException();
	}

	protected virtual SPWorkItemCollection GetWorkItems(SPContentDatabase db, Guid workItemType)
	{
		return db.GetActiveWorkItems(WorkItemType());
	}

	/// <summary>Launches the processing of work items as specified by the job definition and specifies the content database (<see cref="T:Microsoft.SharePoint.Administration.SPContentDatabase" />) and work-item collection (<see cref="T:Microsoft.SharePoint.SPWorkItemCollection" />) for processing.</summary>
	/// <param name="db">Specifies the name of the content database object (<see cref="T:Microsoft.SharePoint.Administration.SPContentDatabase" />) against which to run the timer job.</param>
	/// <param name="workItems">Specifies the work-item collection (<see cref="T:Microsoft.SharePoint.SPWorkItemCollection" />) that contains the runnable work items.</param>
	[Obsolete("Override the ProcessWorkItems method with SPJobState support instead.", false)]
	public virtual void ProcessWorkItems(SPContentDatabase db, SPWorkItemCollection workItems)
	{
		m_obsoleteProcessWorkItemsOverriden = false;
	}

	/// <summary>Launches the processing of work items as specified by the job definition and specifies the content database (<see cref="T:Microsoft.SharePoint.Administration.SPContentDatabase" />) and work-item collection (<see cref="T:Microsoft.SharePoint.SPWorkItemCollection" />) for processing. Also specifies whether to continue fetching work items when an error is encountered.</summary>
	/// <param name="db">Specifies the name of the content database object (<see cref="T:Microsoft.SharePoint.Administration.SPContentDatabase" />) against which to run the timer job.</param>
	/// <param name="workItems">Specifies the work-item collection (<see cref="T:Microsoft.SharePoint.SPWorkItemCollection" />) that contains the runnable work items.</param>
	/// <param name="continueProcessing">Boolean value that specifies whether to continue fetching work items even in cases in which the inner processing loop encounters an error.</param>
	[Obsolete("Override the ProcessWorkItems method with SPJobState support instead.", false)]
	public virtual void ProcessWorkItems(SPContentDatabase db, SPWorkItemCollection workItems, ref bool continueProcessing)
	{
		m_obsoleteProcessWorkItemsOverriden = false;
	}

	protected virtual bool ProcessWorkItems(SPContentDatabase contentDatabase, SPWorkItemCollection workItems, SPJobState jobState)
	{
		bool flag = true;
		ULS.SendTraceTag(1647933550u, ULSCat.msoulscat_WSS_Timer, ULSTraceLevel.Medium, "Begin processing {0} work items for job: {1}", workItems.Count.ToString(CultureInfo.InvariantCulture), base.Name);
		int num = 0;
		int count = workItems.Count;
		int num2 = count / 20;
		if (num2 == 0)
		{
			num2 = 1;
		}
		foreach (SPWorkItem workItem in workItems)
		{
			if (num == 0 && num2 == 1)
			{
				UpdateProgress(5);
			}
			if (jobState.ShouldStop || !flag)
			{
				ULS.SendTraceTag(1647933551u, ULSCat.msoulscat_WSS_Timer, ULSTraceLevel.Medium, "Pausing or stopping work item processing. {0} work items processed for job: {1}", num.ToString(CultureInfo.InvariantCulture), base.Name);
				break;
			}
			if (workItem != null)
			{
				flag |= ProcessWorkItem(contentDatabase, workItems, workItem, jobState);
				if (num % num2 == 0)
				{
					float num3 = (float)(num + 1) / (float)count * 100f;
					UpdateProgress((int)num3);
				}
				num++;
			}
		}
		if (num == count && (num - 1) % num2 != 0)
		{
			UpdateProgress(100);
		}
		return flag;
	}

	protected virtual bool ProcessWorkItem(SPContentDatabase contentDatabase, SPWorkItemCollection workItems, SPWorkItem workItem, SPJobState jobState)
	{
		throw new InvalidOperationException();
	}
}
