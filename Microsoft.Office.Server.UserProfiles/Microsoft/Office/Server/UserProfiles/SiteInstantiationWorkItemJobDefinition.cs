using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.Serialization;
using System.Runtime.Serialization.Formatters.Binary;
using System.Security;
using System.Threading;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Security;
using Microsoft.Office.Server.SiteProvisioning;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

internal class SiteInstantiationWorkItemJobDefinition : SPWorkItemJobDefinition, IDisposable
{
	internal class SiteInstantiationWorkItemJobState : WorkItemTimerJobState
	{
		private static bool fetchWeb = true;

		private static bool fetchUser = true;

		public SiteInstantiationWorkItemJobState()
			: base(fetchWeb, fetchUser)
		{
		}

		protected override void OnSiteChanged(SPWorkItem workItem)
		{
			base.OnSiteChanged(workItem);
		}
	}

	private enum QueuePerfCounterType
	{
		QueueLength,
		QueueWaitTime,
		QueueWaitTimeBase
	}

	private const int ErrorNotEnoughQuota = -2147023080;

	internal const int MaxRetryCount = 4;

	protected const int MaxSubscriptionsInDedicatedContentDB = 8;

	private SiteInstantiationWorkItemJobState m_timerJobState;

	private static Random s_randomGenerator = new Random();

	private static string QueueCountersKeyFormat = "{0}_{1}";

	private static Dictionary<string, PCID> QueuePerfCounters = new Dictionary<string, PCID>
	{
		{
			string.Format(CultureInfo.InvariantCulture, QueueCountersKeyFormat, new object[2]
			{
				Microsoft.Office.Server.UserProfiles.InteractiveMySiteInstantiationWorkItemJobDefinition.GetWorkItemTypeGuid(),
				QueuePerfCounterType.QueueWaitTime
			}),
			PCID.Queue1WaitTime
		},
		{
			string.Format(CultureInfo.InvariantCulture, QueueCountersKeyFormat, new object[2]
			{
				Microsoft.Office.Server.UserProfiles.SecondInteractiveMySiteInstantiationWorkItemJobDefinition.GetWorkItemTypeGuid(),
				QueuePerfCounterType.QueueWaitTime
			}),
			PCID.Queue2WaitTime
		},
		{
			string.Format(CultureInfo.InvariantCulture, QueueCountersKeyFormat, new object[2]
			{
				Microsoft.Office.Server.UserProfiles.NonInteractiveMySiteInstantiationWorkItemJobDefinition.GetWorkItemTypeGuid(),
				QueuePerfCounterType.QueueWaitTime
			}),
			PCID.NonInteractiveQueueWaitTime
		},
		{
			string.Format(CultureInfo.InvariantCulture, QueueCountersKeyFormat, new object[2]
			{
				Microsoft.Office.Server.UserProfiles.InteractiveMySiteInstantiationWorkItemJobDefinition.GetWorkItemTypeGuid(),
				QueuePerfCounterType.QueueWaitTimeBase
			}),
			PCID.Queue1WaitTimeBase
		},
		{
			string.Format(CultureInfo.InvariantCulture, QueueCountersKeyFormat, new object[2]
			{
				Microsoft.Office.Server.UserProfiles.SecondInteractiveMySiteInstantiationWorkItemJobDefinition.GetWorkItemTypeGuid(),
				QueuePerfCounterType.QueueWaitTimeBase
			}),
			PCID.Queue2WaitTimeBase
		},
		{
			string.Format(CultureInfo.InvariantCulture, QueueCountersKeyFormat, new object[2]
			{
				Microsoft.Office.Server.UserProfiles.NonInteractiveMySiteInstantiationWorkItemJobDefinition.GetWorkItemTypeGuid(),
				QueuePerfCounterType.QueueWaitTimeBase
			}),
			PCID.NonInteractiveQueueWaitTimeBase
		}
	};

	private static ThreadSafeDictionary<Guid, bool> NonDedicatedContentDBs = new ThreadSafeDictionary<Guid, bool>();

	private static Guid s_SiteMasterSubscriptionId = Guid.Empty;

	public override int BatchFetchLimit => 5;

	private static Guid SiteMasterSubscriptionId
	{
		get
		{
			if (s_SiteMasterSubscriptionId == Guid.Empty)
			{
				lock (NonDedicatedContentDBs)
				{
					if (s_SiteMasterSubscriptionId == Guid.Empty)
					{
						FieldInfo field = typeof(SPFarm).Assembly.GetType("Microsoft.SharePoint.Administration.SPSiteMaster").GetField("SiteMasterSubscriptionId", BindingFlags.Static | BindingFlags.NonPublic);
						if (field != null)
						{
							s_SiteMasterSubscriptionId = (Guid)field.GetValue(null);
						}
					}
				}
			}
			return s_SiteMasterSubscriptionId;
		}
	}

	private static void ProcessWorkItemCore(Microsoft.Office.Server.UserProfiles.SiteProvisioningTimerJobContext jobParameters)
	{
		DateTime timeNow = DateTime.UtcNow;
		UserProfile userprofile = jobParameters.UserProfile;
		using (SPMonitoredScope scope = new SPMonitoredScope("SiteInstantiationJob:GetUserProfileHelper", 15000u, new SPExecutionTimeCounter(), new SPSqlQueryCounter()))
		{
			if (userprofile == null)
			{
				userprofile = GetUserProfileHelper(jobParameters.User.LoginName, jobParameters.RootSite);
			}
			ULS.PerfmonSet(PCID.MySiteGetUserProfile, Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.GetExecutionTime(scope));
		}
		using SPMonitoredScope scope2 = new SPMonitoredScope("SiteInstantiationJob:ProcessWorkItemCore", 15000u, new SPExecutionTimeCounter(), new SPSqlQueryCounter());
		Microsoft.Office.Server.UserProfiles.Helpers.RunWithUserProfileIdAsCorrelation(userprofile.ID, delegate
		{
			ProcessWorkItemCoreInternal(jobParameters, timeNow, userprofile);
		});
		ULS.PerfmonSet(PCID.MySiteProcessWorkItemCore, Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.GetExecutionTime(scope2));
	}

	internal static void RunPostProcessingTasks(Microsoft.Office.Server.UserProfiles.SiteProvisioningTimerJobContext timerJobCtx, SPSite rootSite)
	{
		timerJobCtx.WorkItemCollection.SubCollection(rootSite, rootSite.RootWeb, 0u, checked((uint)timerJobCtx.WorkItemCollection.Count)).DeleteWorkItem(timerJobCtx.WorkItem.Id);
	}

	private static void ProcessWorkItemCoreInternal(Microsoft.Office.Server.UserProfiles.SiteProvisioningTimerJobContext jobParameters, DateTime timeNow, UserProfile userprofile)
	{
		checked
		{
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SiteInstantiationJob:ProcessWorkItemCoreInternal", 6145996u, 6145998u, 6145997u, jobParameters.User.LoginName, Guid.Empty, null, null, SPLogType.Engagement, new Dictionary<string, object> { 
			{
				"queueType",
				jobParameters.WorkItem.Type
			} });
			double num = timeNow.Subtract(jobParameters.WorkItem.Created).TotalSeconds;
			if (num < 0.0)
			{
				num = 0.0;
			}
			int num2 = ((jobParameters.MySiteInstantiationProperties != null) ? jobParameters.MySiteInstantiationProperties.RetryCount : 0);
			ULS.SendTraceTag(2488462u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "[Processing] Starting SiteInstantiationJob:ProcessWorkItemCore for user: ({0}) on timer ({1}) guid ({2}) on content db ({3}) ({4}). This item was in the queue for current(UTC'{5}') - Created(UTC'{6}') = ({7}) seconds. DeliveryTime(UTC'{8}'). retry attempt {9}", jobParameters.User.LoginName, jobParameters.DisplayName, jobParameters.WorkItem.Type, jobParameters.WorkItemCollection.ContentDatabase.Name, jobParameters.WorkItemCollection.ContentDatabase.Id, timeNow, jobParameters.WorkItem.Created, num, jobParameters.WorkItem.DeliveryDate, num2);
			IncrementQueuePerfCounter(QueuePerfCounterType.QueueWaitTime, jobParameters.WorkItem.Type, (long)num);
			IncrementQueuePerfCounter(QueuePerfCounterType.QueueWaitTimeBase, jobParameters.WorkItem.Type, 100L);
			try
			{
				if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GeneralSiteProvPhase1))
				{
					Microsoft.Office.Server.UserProfiles.MySiteProvisioningContext provCtx = new Microsoft.Office.Server.UserProfiles.MySiteProvisioningContext(jobParameters.RootSite, jobParameters.ContentDatabase, num2, (jobParameters.MySiteInstantiationProperties != null) ? jobParameters.MySiteInstantiationProperties.PreferredLanguage : 0, userprofile);
					Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager mySiteInstantiationManager = new Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager(provCtx);
					mySiteInstantiationManager.CreateSite();
				}
				else
				{
					userprofile.CreatePersonalSite(jobParameters.ContentDatabase);
				}
				ULS.SendTraceTag(7632219u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Monitorable, "[Completed] Successfully completed CreatePersonalSite for user: ({0}) on timer ({1}) guid ({2}) on content db ({3}) ({4}) on retry attempt: {5}, site creation attempt: [{6}]", jobParameters.User.LoginName, jobParameters.DisplayName, jobParameters.WorkItem.Type, jobParameters.WorkItemCollection.ContentDatabase.Name, jobParameters.WorkItemCollection.ContentDatabase.Id, num2, userprofile.PersonalSiteNumberOfRetries);
				sPReliabilityMonitor.Success();
			}
			catch (Exception ex)
			{
				ULS.SendExceptionTag(2397451u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ex, "Exception during creation of personal site from SiteInstantiationWorkItemJobDefinition::ProcessWorkItemCore() for {0} on timer ({1}) guid ({2}) on content db ({3}) ({4}) on retry attempt: {5}, site creation attempt: [{6}]", jobParameters.User.LoginName, jobParameters.DisplayName, jobParameters.WorkItem.Type, jobParameters.WorkItemCollection.ContentDatabase.Name, jobParameters.WorkItemCollection.ContentDatabase.Id, num2, userprofile.PersonalSiteNumberOfRetries);
				sPReliabilityMonitor.UnexpectedFailure(ex);
				throw;
			}
			jobParameters.WorkItemCollection.SubCollection(jobParameters.RootSite, jobParameters.RootSite.RootWeb, 0u, (uint)jobParameters.WorkItemCollection.Count).DeleteWorkItem(jobParameters.WorkItem.Id);
		}
	}

	public SiteInstantiationWorkItemJobDefinition()
	{
	}

	public SiteInstantiationWorkItemJobDefinition(string displayName, SPWebApplication webApplication)
		: base(displayName, webApplication)
	{
	}

	public override void Execute(SPJobState jobState)
	{
		m_timerJobState = new SiteInstantiationWorkItemJobState();
		ULS.SendTraceTag(2488464u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "<LogTimerJobInstance> Starting timer {0} ({1}) for web application: {2}. Function: SiteInstantiationJob:Execute", DisplayName, WorkItemType(), base.WebApplication.Name);
		try
		{
			base.Execute(jobState);
			ULS.SendTraceTag(2488465u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "<LogTimerJobInstance> Finishing on timer {0} ({1}) for web application: {2}.  Function: SiteInstantiationJob:Execute", DisplayName, WorkItemType(), base.WebApplication.Name);
		}
		finally
		{
			m_timerJobState.Dispose();
			m_timerJobState = null;
		}
	}

	protected override bool ProcessWorkItem(SPContentDatabase db, SPWorkItemCollection workItems, SPWorkItem workItem, SPJobState jobState)
	{
		TimerJobUtility timerJobUtility = new TimerJobUtility(DisplayName, jobState);
		return timerJobUtility.ProcessWorkItem(workItems, workItem, m_timerJobState, delegate(SPWorkItem wi, WorkItemTimerJobState tjs)
		{
			Microsoft.Office.Server.UserProfiles.SiteProvisioningTimerJobContext timerJobCtx = new Microsoft.Office.Server.UserProfiles.SiteProvisioningTimerJobContext
			{
				DisplayName = DisplayName,
				RootSite = tjs.Site,
				User = tjs.User,
				WorkItem = workItem,
				WorkItemCollection = workItems
			};
			if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GeneralSiteProvPhase1) && VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GeneralSiteProvPhase2) && IsNewWorkItemType(workItem))
			{
				ProcessWorkItem(timerJobCtx, tjs.Site);
			}
			else
			{
				ProcessWorkItem(timerJobCtx);
			}
		}, WorkItemErrorProcessor);
	}

	private static bool IsNewWorkItemType(SPWorkItem workItem)
	{
		return workItem.SubType != Guid.Empty;
	}

	private static void ProcessWorkItem(Microsoft.Office.Server.UserProfiles.SiteProvisioningTimerJobContext timerJobCtx, SPSite rootSite)
	{
		SPSecurity.RunWithElevatedPrivileges(delegate
		{
			ULS.SendTraceTag(7632203u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "SiteInstantiationWorkItemJobDefinition.ProcessWorkItem started for ManagerType ({0})", timerJobCtx.WorkItem.SubType);
			RecordWorkItemPerformance(timerJobCtx);
			Exception ex;
			Microsoft.Office.Server.SiteProvisioning.SiteProvisioningContext siteProvisioningContext = Microsoft.Office.Server.SiteProvisioning.SiteProvisioningSerializer.TryDeserializeProvisioningContext(timerJobCtx.WorkItem, rootSite, out ex);
			if (siteProvisioningContext == null)
			{
				ULS.SendTraceTag(7463297u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.High, "SiteInstantiationWorkItemJobDefinition.ProcessWorkItem: Failed to deserialize provisioning context");
				throw new Microsoft.Office.Server.SiteProvisioning.SiteProvisioningException(Microsoft.Office.Server.SiteProvisioning.SiteProvisioningExceptionType.Deserialization, ex, null, isRetryable: false);
			}
			siteProvisioningContext.TimerJobContext = timerJobCtx;
			Microsoft.Office.Server.SiteProvisioning.BaseSiteProvisioningManager baseSiteProvisioningManager = Microsoft.Office.Server.SiteProvisioning.SiteProvisioningSerializer.ReconstructProvisioningManager(siteProvisioningContext, timerJobCtx.WorkItem.SubType);
			baseSiteProvisioningManager.CreateSite();
			RunPostProcessingTasks(timerJobCtx, rootSite);
			ULS.SendTraceTag(7632204u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "SiteInstantiationWorkItemJobDefinition.ProcessWorkItem succeeded for ManagerType ({0}) '{1}' on retry count '{2}'", baseSiteProvisioningManager.GetType().GUID, baseSiteProvisioningManager.GetType().Name, siteProvisioningContext.RetryCount);
		});
	}

	internal static void ProcessWorkItem(Microsoft.Office.Server.UserProfiles.SiteProvisioningTimerJobContext timerJobCtx)
	{
		SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SiteInstantiationJob:ProcessWorkItem", 6145999u, 6146001u, 6146000u, timerJobCtx.User.LoginName, Guid.Empty, null, null, SPLogType.Engagement, new Dictionary<string, object> { 
		{
			"queueType",
			timerJobCtx.WorkItem.Type
		} });
		CultureInfo currentCulture = Thread.CurrentThread.CurrentCulture;
		CultureInfo currentUICulture = Thread.CurrentThread.CurrentUICulture;
		if (timerJobCtx.WorkItem.BinaryPayload != null)
		{
			timerJobCtx.MySiteInstantiationProperties = TryDeserialize(timerJobCtx.WorkItem.BinaryPayload);
		}
		try
		{
			Thread.CurrentThread.CurrentCulture = timerJobCtx.RootSite.RootWeb.Locale;
			Thread.CurrentThread.CurrentUICulture = timerJobCtx.RootSite.RootWeb.UICulture;
			ProcessWorkItemCore(timerJobCtx);
			sPReliabilityMonitor.Success();
			ULS.PerfmonIncrement(PCID.ProcessWorkItemSuccess, 1L);
		}
		catch (Exception ex)
		{
			int num = ((timerJobCtx.MySiteInstantiationProperties != null) ? timerJobCtx.MySiteInstantiationProperties.RetryCount : 0);
			ULS.SendTraceTag(7632220u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "SiteInstantiationJob:ProcessWorkItem: ProcessWorkItemCore for My Site Instantiation for: '{0}' failed on retry attempt: {2} on Queue: [{3}], workitem Id: [{4}], site: [{5}], UserId: [{6}]. Error Message: {1}", timerJobCtx.User.LoginName, ex.ToString(), num, timerJobCtx.WorkItem.Type, timerJobCtx.WorkItem.Id, (timerJobCtx.RootSite != null) ? timerJobCtx.RootSite.Url : timerJobCtx.WorkItem.SiteId.ToString(), timerJobCtx.WorkItem.UserId);
			ULSEvent.eventMySiteProvisioningAllFailures.Send(timerJobCtx.User.LoginName, ULS.CorrelationGetVisibleID().ToString(), num.ToString(), timerJobCtx.WorkItem.Type.ToString(), ex.ToString());
			sPReliabilityMonitor.UnexpectedFailure(ex);
			ULS.PerfmonIncrement(PCID.ProcessWorkItemFailure, 1L);
			throw;
		}
		finally
		{
			Thread.CurrentThread.CurrentCulture = currentCulture;
			Thread.CurrentThread.CurrentUICulture = currentUICulture;
			sPReliabilityMonitor.Dispose();
		}
	}

	protected override SPWorkItemCollection GetWorkItems(SPContentDatabase db, Guid workItemType)
	{
		SPWorkItemCollection sPWorkItemCollection = base.GetWorkItems(db, workItemType);
		try
		{
			if (sPWorkItemCollection == null || sPWorkItemCollection.Count == 0)
			{
				bool isEnabled = false;
				if (DarkDeploymentUtility.TryGetIsFeatureEnabled(ExpFeatureId.MySitesProvInDedicatedDB, null, Guid.Empty, out isEnabled) && isEnabled && !NonDedicatedContentDBs.ContainsKey(db.Id))
				{
					SPSiteSubscriptionCollection siteSubscriptions = db.SiteSubscriptions;
					if (siteSubscriptions != null && siteSubscriptions.Count > 0)
					{
						if (siteSubscriptions.Count <= 8)
						{
							Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(base.WebApplication);
							SPContentDatabase sPContentDatabase = null;
							foreach (SPSiteSubscription item in siteSubscriptions)
							{
								try
								{
									if (item.Id.Id == SiteMasterSubscriptionId)
									{
										continue;
									}
									string mySitePortalUrl = proxy.GetMySitePortalUrl(SPUrlZone.Default, item.Id.Id);
									if (string.IsNullOrEmpty(mySitePortalUrl))
									{
										continue;
									}
									using SPSite sPSite = new SPSite(mySitePortalUrl);
									if (!(sPSite.ContentDatabase.Id == db.Id))
									{
										if (!(sPContentDatabase == null))
										{
											sPContentDatabase = null;
											break;
										}
										sPContentDatabase = sPSite.ContentDatabase;
									}
								}
								catch (Exception ex)
								{
									ULS.SendTraceTag(4571719u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "Unexpected error looking my Site Host for subscription: {0}, DB: {1}, Error: {2}", item.Id.ToString(), db.Name, ex.ToString());
								}
							}
							if (sPContentDatabase != null)
							{
								sPWorkItemCollection = sPContentDatabase.GetActiveWorkItems(workItemType);
								ULS.SendTraceTag(4571720u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "Getting workItems from MY site host's content DB. Current DB Name: {0}, MY site host DB Name: {1} ", db.Name, sPContentDatabase.Name);
							}
						}
						else if (!NonDedicatedContentDBs.ContainsKey(db.Id))
						{
							NonDedicatedContentDBs.Add(db.Id, value: true);
						}
					}
				}
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(6354522u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "GetWorkItems: Error getting workitems. db:[{0}], workItemType: [{1}], error: {2} ", db.Name, workItemType, ex2.ToString());
		}
		return sPWorkItemCollection;
	}

	private static Microsoft.Office.Server.UserProfiles.MySiteInstantiationProperties TryDeserialize(byte[] binaryPayload)
	{
		Microsoft.Office.Server.UserProfiles.MySiteInstantiationProperties result = null;
		try
		{
			if (binaryPayload != null)
			{
				result = DeserializeObjectFromBinary<Microsoft.Office.Server.UserProfiles.MySiteInstantiationProperties>(binaryPayload);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4485633u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "Unexpected error deserializing SiteProvisioningContext: {0}", ex.ToString());
		}
		return result;
	}

	private bool WorkItemErrorProcessor(SPWorkItem workItem, Exception exception)
	{
		return WorkItemErrorProcessor(workItem, exception, m_timerJobState.User, m_timerJobState.Site);
	}

	internal static bool WorkItemErrorProcessor(SPWorkItem workItem, Exception exception, SPUser user, SPSite rootSite)
	{
		if (workItem == null || exception == null)
		{
			return false;
		}
		string text = null;
		string text2 = ((rootSite != null) ? rootSite.Url : workItem.SiteId.ToString());
		checked
		{
			try
			{
				Microsoft.Office.Server.SiteProvisioning.SiteProvisioningContext siteProvisioningContext = null;
				if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GeneralSiteProvPhase1) && VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GeneralSiteProvPhase2) && workItem.BinaryPayload != null)
				{
					siteProvisioningContext = Microsoft.Office.Server.SiteProvisioning.SiteProvisioningSerializer.TryDeserializeProvisioningContext(workItem, rootSite, out var _);
				}
				if (siteProvisioningContext != null)
				{
					text = ((user != null) ? user.LoginName : siteProvisioningContext.Owner);
					string text3 = ((!string.IsNullOrEmpty(workItem.TextPayload)) ? workItem.TextPayload : ((siteProvisioningContext.DesiredAbsoluteUri != null) ? siteProvisioningContext.DesiredAbsoluteUri.ToString() : string.Empty));
					ULS.SendTraceTag(4485634u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Unexpected, "SiteInstantiationJob:WorkItemErrorProcessor: ProcessWorkItem for My Site Instantiation for: '{0}' for workitem Id: [{3}] prov manager: ({4}) '{5}' for site url '{6}' failed on retry attempt: {2} . Error Message: {1}", text, exception.ToString(), siteProvisioningContext.RetryCount, workItem.Id, siteProvisioningContext.ManagerType.GUID, siteProvisioningContext.ManagerType.Name, text3);
					if (!IsRetryableException(exception))
					{
						return false;
					}
					if (siteProvisioningContext.RetryCount >= 4)
					{
						ULS.SendTraceTag(4485635u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "SiteInstantiationJob:ProcessWorkItem: ProcessWorkItem for My Site Instantiation for: '{0}' for workitem Id: [{4}] prov manager: ({5}) '{6}' for site url '{7}' on retry attempt: {1} has reached maximum retry attempts {2}. Removing item from the queue. Error: {3}", text, siteProvisioningContext.RetryCount, 4, exception.ToString(), workItem.Id, siteProvisioningContext.ManagerType.GUID, siteProvisioningContext.ManagerType.Name, text3);
						return false;
					}
					siteProvisioningContext.RetryCount++;
					workItem.BinaryPayload = Microsoft.Office.Server.SiteProvisioning.SiteProvisioningSerializer.SerializeObjectToBinaryFormat(siteProvisioningContext);
					workItem.Update();
					ULS.SendTraceTag(4485636u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "SiteInstantiationJob:ProcessWorkItem: ProcessWorkItem for My Site Instantiation for: '{0}' for workitemId: [{2}] prov manager: ({3}) '{4}' for site url '{5}' or site '{1}'is put back into the queue as it failed.", text, text2, workItem.Id, siteProvisioningContext.ManagerType.GUID, siteProvisioningContext.ManagerType.Name, text3);
					return true;
				}
				Microsoft.Office.Server.UserProfiles.MySiteInstantiationProperties mySiteInstantiationProperties = null;
				text = ((user != null) ? user.LoginName : workItem.TextPayload);
				if (workItem.BinaryPayload != null)
				{
					mySiteInstantiationProperties = TryDeserialize(workItem.BinaryPayload);
				}
				int num = mySiteInstantiationProperties?.RetryCount ?? 0;
				ULS.SendTraceTag(7463299u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "SiteInstantiationJob:WorkItemErrorProcessor: ProcessWorkItem for My Site Instantiation for: ['{0}'], UserId: [{3}] on host site: [{4}] failed on retry attempt: {2} . Error Message: {1}", text, exception.ToString(), num, workItem.UserId, text2);
				if (!IsRetryableException(exception))
				{
					return false;
				}
				if (num >= 4)
				{
					ULS.SendTraceTag(7463300u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "SiteInstantiationJob:ProcessWorkItem: ProcessWorkItem for My Site Instantiation for: '{0}', UserId: [{1}] on retry attempt: {2} has reached maximum retry attempts {3} for site host: [{4}] . Removing item from the queue. Error: {5}", text, workItem.UserId, num, 4, text2, exception.ToString());
					return false;
				}
				if (mySiteInstantiationProperties == null)
				{
					mySiteInstantiationProperties = new Microsoft.Office.Server.UserProfiles.MySiteInstantiationProperties();
				}
				mySiteInstantiationProperties.RetryCount++;
				workItem.BinaryPayload = Microsoft.Office.Server.SiteProvisioning.SiteProvisioningSerializer.SerializeObjectToBinaryFormat(mySiteInstantiationProperties);
				workItem.Update();
				ULS.SendTraceTag(7463301u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "SiteInstantiationJob:ProcessWorkItem: ProcessWorkItem for My Site Instantiation for: '{0}', UserId: [{1}] for site '{2}'is put back into the queue as it failed. ", text, workItem.UserId, text2);
				return true;
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(6570053u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "SiteInstantiationJob:WorkItemErrorProcessor. Error occured - user: [{0}], UserId: [{1}], site: [{2}], Error: {3}", text, workItem.UserId, text2, ex2.ToString());
			}
			return false;
		}
	}

	public void Dispose()
	{
	}

	private static UserProfile GetUserProfileHelper(string accountName, SPSite theSite)
	{
		UserProfileManager userProfileManager = new UserProfileManager(SPServiceContext.GetContext(theSite));
		return userProfileManager.GetUserProfile(accountName, doNotResolveToMasterAccount: false, loadFullProfile: true);
	}

	private static Guid GetWorkItemGuidHelper(bool isInteractive, SPSite rootSite)
	{
		if (isInteractive)
		{
			bool flag = false;
			try
			{
				SPWebApplication webApplication = rootSite.WebApplication;
				Microsoft.Office.Server.UserProfiles.MySiteInstantiationJobConfigSettings child = webApplication.GetChild<Microsoft.Office.Server.UserProfiles.MySiteInstantiationJobConfigSettings>(Microsoft.Office.Server.UserProfiles.MySiteInstantiationJobConfigSettings.MySiteInstantiationJobConfigSettingsName);
				if (child != null)
				{
					if (2 == child.NumberOfInstantiationQueues)
					{
						flag = true;
					}
					ULS.SendTraceTag(2488466u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "[Config setting] GetWorkItemGuidHelper: settings.NumberOfInstantiationQueues retrieved is {0}.", child.NumberOfInstantiationQueues);
				}
			}
			catch (Exception ex)
			{
				ULS.SendExceptionTag(2488467u, ULSCat.msoulscat_SiteProvisioning, ex, "GetWorkItemGuidHelper: Swallowing exception trying to retrieve MySiteInstantiationJobConfigSettings");
			}
			ULS.SendTraceTag(2488468u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "[Choosing Enque algorithm] GetWorkItemGuidHelper: Should we use two queues: {0}. IsInteractive: {1}.", flag, isInteractive);
			if (!flag)
			{
				ULS.SendTraceTag(2488469u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "[Enque selection] GetWorkItemGuidHelper: Choosing first interactive queue instance as we are using only one queue.");
				return Microsoft.Office.Server.UserProfiles.InteractiveMySiteInstantiationWorkItemJobDefinition.GetWorkItemTypeGuid();
			}
			int num = -1;
			lock (s_randomGenerator)
			{
				num = s_randomGenerator.Next(2);
			}
			if (num == 0)
			{
				ULS.SendTraceTag(2488470u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "[Enque selection] GetWorkItemGuidHelper: Choosing first interactive queue instance.");
				return Microsoft.Office.Server.UserProfiles.InteractiveMySiteInstantiationWorkItemJobDefinition.GetWorkItemTypeGuid();
			}
			ULS.SendTraceTag(2488472u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "[Enque selection] GetWorkItemGuidHelper: Choosing second interactive queue instance.");
			return Microsoft.Office.Server.UserProfiles.SecondInteractiveMySiteInstantiationWorkItemJobDefinition.GetWorkItemTypeGuid();
		}
		return Microsoft.Office.Server.UserProfiles.NonInteractiveMySiteInstantiationWorkItemJobDefinition.GetWorkItemTypeGuid();
	}

	public static void AddWorkItem(UserProfile profile, bool isInteractive, out Guid workItemType)
	{
		Guid wiType = Guid.Empty;
		try
		{
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				using SPSite mySiteHost = new SPSite(profile.MakeAbsolutePersonalSiteHostUrl());
				using (new SPMonitoredScope("SiteInstantiationJob:AddWorkItem", 15000u, new SPExecutionTimeCounter(), new SPSqlQueryCounter()))
				{
					AddWorkItemElev(profile, isInteractive, mySiteHost, out wiType);
				}
			});
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4571721u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "SiteInstantiationWorkItemJobDefinition::AddWorkItem: Failed during {0} queuing operation for My Site Instantiation for: '{1}'. Error Message: {2}", isInteractive ? "Interactive" : "Non-Interactive", profile.AccountName, ex.ToString());
			throw;
		}
		workItemType = wiType;
	}

	internal static void AddWorkItem(Microsoft.Office.Server.SiteProvisioning.SiteProvisioningContext provCtx, bool isInteractive, out Guid workItemType)
	{
		Guid wiType = Guid.Empty;
		try
		{
			CommonUtility.ConfirmNotNull(provCtx, "provCtx");
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				SPSite rootSite = provCtx.RootSite;
				try
				{
					SPSite sPSite = (provCtx.RootSite = new SPSite(provCtx.RootSiteUri.ToString()));
					using (sPSite)
					{
						using (new SPMonitoredScope("SiteInstantiationJob:AddWorkItem", 15000u, new SPExecutionTimeCounter(), new SPSqlQueryCounter()))
						{
							AddWorkItemElev(provCtx, isInteractive, out wiType);
						}
					}
				}
				finally
				{
					provCtx.RootSite = rootSite;
				}
			});
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7463302u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Unexpected, "SiteInstantiationWorkItemJobDefinition::AddWorkItem: Failed during {0} queuing operation for My Site Instantiation for: '{1}'. Error Message: {2}", isInteractive ? "Interactive" : "Non-Interactive", provCtx.Owner, ex.ToString());
			throw;
		}
		workItemType = wiType;
	}

	private static void AddWorkItemElev(UserProfile up, bool isInteractive, SPSite mySiteHost)
	{
		AddWorkItemElev(up, isInteractive, mySiteHost, out var _);
	}

	private static void AddWorkItemElev(UserProfile up, bool isInteractive, SPSite mySiteHost, out Guid workItemType)
	{
		SPReliabilityMonitor monitor = new SPReliabilityMonitor("MySite Enque", 5560404u, 5560407u, 5560409u, up.AccountName, Guid.Empty, null, null, SPLogType.Engagement, new Dictionary<string, object> { { "isInteractive", isInteractive } });
		if (up == null)
		{
			monitor.ExpectedFailure(TaggingUtilities.ReserveTag(6566165u), "null userProfile");
			throw new ArgumentNullException("up");
		}
		if (mySiteHost == null)
		{
			monitor.ExpectedFailure(TaggingUtilities.ReserveTag(6566166u), "null mySiteHost");
			throw new ArgumentNullException("mySiteHost");
		}
		Guid wiType = Guid.Empty;
		Microsoft.Office.Server.UserProfiles.Helpers.RunWithAllowUnsafeUpdates(mySiteHost.RootWeb, delegate
		{
			bool flag = false;
			try
			{
				SPUser sPUser = Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager.EnsureUserAndFixQuota(up.AccountName, mySiteHost);
				if (sPUser == null)
				{
					monitor.ExpectedFailure(5560405u, "User not found.");
					ULS.SendTraceTag(6146002u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "[Enque rejected] SiteInstantiationWorkItemJobDefinition::AddWorkItem: Not queuing {0} MySite instantiation for: '{1}' under my site host {2} since user not found.", isInteractive ? "Interactive" : "Non-Interactive", up.AccountName, mySiteHost.Url);
					ULSEvent.eventMySiteEnqueueUserNotFound.Send(up.AccountName, ULS.CorrelationGetVisibleID().ToString(), isInteractive ? "Interactive" : "Non-Interactive");
					throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Unable to find user {0} in Site {1}", new object[2] { up.AccountName, mySiteHost.Url }));
				}
				int iD = sPUser.ID;
				if (!IsRootSiteVersionCompatible(mySiteHost))
				{
					monitor.ExpectedFailure(5560406u, "MySite Host version is less than the subscription.");
					ULS.SendTraceTag(4060438u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "[Enque rejected] SiteInstantiationWorkItemJobDefinition::AddWorkItem: Not queuing {0} MySite instantiation for: '{1}' since the MY Site Host's [{2}] version [{3}] is less than the subscription's.", isInteractive ? "Interactive" : "Non-Interactive", up.AccountName, mySiteHost.Url, mySiteHost.CompatibilityLevel);
					return;
				}
				if (!HasPendingRequestInQueue(mySiteHost, iD, out wiType))
				{
					wiType = GetWorkItemGuidHelper(isInteractive, mySiteHost);
					mySiteHost.AddWorkItem(Guid.NewGuid(), DateTime.UtcNow, wiType, mySiteHost.RootWeb.ID, mySiteHost.ID, -1, fSetWebId: false, Guid.NewGuid(), Guid.NewGuid(), iD, null, up.AccountName, Guid.Empty);
					flag = true;
					ULS.SendTraceTag(7632221u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "[Enque complete] SiteInstantiationWorkItemJobDefinition::AddWorkItem: Queued {0} MySite instantiation for: '{1}'.", isInteractive ? "Interactive" : "Non-Interactive", up.AccountName);
					monitor.Success();
				}
				else
				{
					monitor.ExpectedFailure(5560408u, "MySite is already enqueued.");
					ULS.SendTraceTag(2397456u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "[Enque rejected] SiteInstantiationWorkItemJobDefinition::AddWorkItem: Not queuing in {0} MySite instantiation for: '{1}' , host: {2} since the user is already pending in one of the queues.", isInteractive ? "Interactive" : "Non-Interactive", up.AccountName, mySiteHost.Url);
				}
			}
			catch (UnauthorizedAccessException ex)
			{
				if (mySiteHost.ContentDatabase.IsReadOnly)
				{
					monitor.ExpectedFailure(6366741u, "The database is in readonly state.");
					ULS.SendTraceTag(6366742u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "[Enque rejected] SiteInstantiationWorkItemJobDefinition::AddWorkItem: Not queuing in {0} MySite instantiation for: '{1}' , host: {2}. The database is in readonly state.", isInteractive ? "Interactive" : "Non-Interactive", up.AccountName, mySiteHost.Url);
				}
				else
				{
					LogEnqueueFailure(monitor, up.AccountName, isInteractive, null, ex);
				}
				throw;
			}
			catch (SPException ex2)
			{
				if (ex2.ErrorCode == -2147023080)
				{
					monitor.ExpectedFailure(TaggingUtilities.ReserveTag(6873856u), "Quota limit has been reached.");
				}
				else
				{
					LogEnqueueFailure(monitor, up.AccountName, isInteractive, null, ex2);
				}
				throw;
			}
			catch (Exception ex3)
			{
				LogEnqueueFailure(monitor, up.AccountName, isInteractive, null, ex3);
				throw;
			}
			finally
			{
				monitor.Dispose();
			}
			if (flag)
			{
				LogQueueLength(mySiteHost, wiType);
				Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager.UpdatePersonalSiteState(up, PersonalSiteInstantiationState.Enqueued, allowUnsafeUpdates: true);
			}
		});
		workItemType = wiType;
	}

	private static void AddWorkItemElev(Microsoft.Office.Server.SiteProvisioning.SiteProvisioningContext provCtx, bool isInteractive, out Guid workItemType)
	{
		SPReliabilityMonitor monitor = new SPReliabilityMonitor("MySite Enque", 5560404u, 5560407u, 5560409u, provCtx.Owner, Guid.Empty, null, null, SPLogType.Engagement, new Dictionary<string, object>
		{
			{ "isInteractive", isInteractive },
			{
				"managerType",
				provCtx.ManagerType.GUID
			}
		});
		if (provCtx.RootSite == null)
		{
			monitor.ExpectedFailure(TaggingUtilities.ReserveTag(7463304u), "null root site");
			throw new ArgumentException("provCtx.RootSite cannot be null");
		}
		byte[] binaryPayload = Microsoft.Office.Server.SiteProvisioning.SiteProvisioningSerializer.SerializeObjectToBinaryFormat(provCtx);
		Guid wiType = Guid.Empty;
		Microsoft.Office.Server.UserProfiles.Helpers.RunWithAllowUnsafeUpdates(provCtx.RootSite.RootWeb, delegate
		{
			bool flag = false;
			try
			{
				SPUser sPUser = provCtx.RootSite.RootWeb.EnsureUser(provCtx.Owner);
				if (sPUser == null)
				{
					monitor.ExpectedFailure(TaggingUtilities.ReserveTag(7649357u), "User not found.");
					ULS.SendTraceTag(7463305u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "[Enque rejected] SiteInstantiationWorkItemJobDefinition::AddWorkItem: Not queuing {0} MySite instantiation for: '{1}' under my site host {2} since user not found.", isInteractive ? "Interactive" : "Non-Interactive", provCtx.Owner, provCtx.RootSite.Url);
					ULSEvent.eventMySiteEnqueueUserNotFound.Send(provCtx.Owner, ULS.CorrelationGetVisibleID().ToString(), isInteractive ? "Interactive" : "Non-Interactive");
					throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "Unable to find user {0} in Site {1}", new object[2] { provCtx.Owner, provCtx.RootSiteUri }));
				}
				int iD = sPUser.ID;
				string serverRelativeUrl = Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.GetServerRelativeUrl(provCtx.DesiredAbsoluteUri);
				if (!HasPendingRequestInQueue(provCtx.RootSite, hasUserId: true, iD, provCtx.ManagerType.GUID, serverRelativeUrl, out wiType))
				{
					wiType = GetWorkItemGuidHelper(isInteractive, provCtx.RootSite);
					Guid guid = provCtx.RootSite.AddWorkItem(Guid.NewGuid(), DateTime.UtcNow, wiType, provCtx.ManagerType.GUID, provCtx.RootSite.RootWeb.ID, provCtx.RootSite.ID, -1, fSetWebId: false, Guid.NewGuid(), Guid.NewGuid(), iD, binaryPayload, serverRelativeUrl, Guid.Empty, useExponentialRetryBackOff: true);
					flag = true;
					ULS.SendTraceTag(7463306u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "[Enque complete] SiteInstantiationWorkItemJobDefinition::AddWorkItem: Queued {0} Site instantiation for: '{1}' at: '{2}' for workitem Id: [{3}] prov manager: ({4}) '{5}'. IsShareByEmailGuestUser:[{6}]", isInteractive ? "Interactive" : "Non-Interactive", provCtx.Owner, serverRelativeUrl, guid, provCtx.ManagerType.GUID, provCtx.ManagerType.Name, provCtx.IsShareByEmailGuestUser);
					monitor.Success();
				}
				else
				{
					monitor.ExpectedFailure(5560408u, "MySite is already enqueued.");
					ULS.SendTraceTag(7463307u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "[Enque rejected] SiteInstantiationWorkItemJobDefinition::AddWorkItem: Not queuing in {0} MySite instantiation for: '{1}' , host: {2} since the user is already pending in one of the queues.", isInteractive ? "Interactive" : "Non-Interactive", provCtx.Owner, provCtx.RootSiteUri);
				}
			}
			catch (UnauthorizedAccessException ex)
			{
				if (provCtx.RootSite.ContentDatabase.IsReadOnly)
				{
					monitor.ExpectedFailure(6366741u, "The database is in readonly state.");
					ULS.SendTraceTag(7463308u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "[Enque rejected] SiteInstantiationWorkItemJobDefinition::AddWorkItem: Not queuing in {0} MySite instantiation for: '{1}' , host: {2}. The database is in readonly state.", isInteractive ? "Interactive" : "Non-Interactive", provCtx.Owner, provCtx.RootSiteUri);
				}
				else
				{
					LogEnqueueFailure(monitor, provCtx.Owner, isInteractive, provCtx.ManagerType, ex);
				}
				throw;
			}
			catch (SPException ex2)
			{
				if (ex2.ErrorCode == -2147023080)
				{
					monitor.ExpectedFailure(TaggingUtilities.ReserveTag(7463309u), "Quota limit has been reached.");
					ULS.SendTraceTag(7620130u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "[Enque rejected] SiteInstantiationWorkItemJobDefinition::AddWorkItem: Not queuing in {0} MySite instantiation for: '{1}' , host: {2}. Quota limit has been reached.", isInteractive ? "Interactive" : "Non-Interactive", provCtx.Owner, provCtx.RootSiteUri);
				}
				else
				{
					LogEnqueueFailure(monitor, provCtx.Owner, isInteractive, provCtx.ManagerType, ex2);
				}
				throw;
			}
			catch (Exception ex3)
			{
				LogEnqueueFailure(monitor, provCtx.Owner, isInteractive, provCtx.ManagerType, ex3);
				throw;
			}
			finally
			{
				monitor.Dispose();
			}
			if (flag)
			{
				LogQueueLength(provCtx.RootSite, wiType);
			}
		});
		workItemType = wiType;
	}

	private static bool IsRootSiteVersionCompatible(SPSite rootSite)
	{
		try
		{
			SPCompatibilityRange compatibilityRange = Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.GetCompatibilityRange(rootSite);
			return rootSite.CompatibilityLevel >= compatibilityRange.MinCompatibilityLevel;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(4060439u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "SiteInstantiationWorkItemJobDefinition::IsMySiteHostVersionCompatible: Exception when trying to determine compatibility of MY site host [{0}]. Exception: {1}", rootSite.Url, ex.ToString());
			return true;
		}
	}

	private static void LogQueueLength(SPSite rootSite, Guid workItemType)
	{
		int num = 0;
		try
		{
			num = SPWorkItemCollection.GetWorkItemCount(rootSite.ContentDatabase, workItemType);
			ULS.SendTraceTag(7632222u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "[Post Enque] Queue length is: ({0}) on queue: ({1}) for content db: ({2}) with id: ({3}). Aside: MySite Host for this request: ({4})", num, workItemType, rootSite.ContentDatabase.Name, rootSite.ContentDatabase.Id, rootSite.Url);
		}
		catch (SqlException ex)
		{
			ULS.SendExceptionTag(2488474u, ULSCat.msoulscat_SiteProvisioning, ex, "Swallowing SQLException that occurred when trying to log queue length for {0} : {1}", rootSite.Url, workItemType);
		}
	}

	private static void LogEnqueueFailure(SPReliabilityMonitor monitor, string owner, bool isInteractive, Type managerType, Exception ex)
	{
		monitor.UnexpectedFailure(ex);
		ULS.SendTraceTag(7632223u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Unexpected, "SiteInstantiationWorkItemJobDefinition::AddWorkItem: Failed during {0} queuing operation for My Site Instantiation for: '{1}'. Prov manager: ({2}) '{3}'. Error Message: {4}", isInteractive ? "Interactive" : "Non-Interactive", owner, (managerType == null) ? string.Empty : managerType.GUID.ToString(), (managerType == null) ? string.Empty : managerType.Name, ex.ToString());
		ULSEvent.eventMySiteEnqueueAllFailures.Send(owner, ULS.CorrelationGetVisibleID().ToString(), isInteractive ? "Interactive" : "Non-Interactive", ex.ToString());
	}

	internal static bool HasPendingRequestInQueue(SPSite rootSite, bool hasUserId, int userId, Guid subType, string textPayload, out Guid workItemType)
	{
		workItemType = Guid.Empty;
		bool result = false;
		try
		{
			result = SPWorkItemCollection.DoesWorkItemWithPayloadExist(rootSite.ContentDatabase, rootSite.ID, rootSite.ID, hasUserId, userId, subType, textPayload, out workItemType, Microsoft.Office.Server.UserProfiles.InteractiveMySiteInstantiationWorkItemJobDefinition.GetWorkItemTypeGuid(), Microsoft.Office.Server.UserProfiles.SecondInteractiveMySiteInstantiationWorkItemJobDefinition.GetWorkItemTypeGuid(), Microsoft.Office.Server.UserProfiles.NonInteractiveMySiteInstantiationWorkItemJobDefinition.GetWorkItemTypeGuid());
			return result;
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(2397458u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Unexpected, "Swallowing SQLException that occurred when trying to see if user already has a pending request: {0}", ex.ToString());
			return result;
		}
		catch (NotSupportedException ex2)
		{
			if (ex2.Message.StartsWith("GetWorkItemWithPayload", StringComparison.InvariantCulture) && hasUserId)
			{
				ULS.SendTraceTag(7463312u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.High, "DB doesn't support GetWorkItemsWithPayload yet, falling back to old query");
				return HasPendingRequestInQueue(rootSite, userId, out workItemType);
			}
			throw;
		}
	}

	internal static bool HasPendingRequestInQueue(SPSite mySiteHost, int userId, out Guid workItemType)
	{
		bool flag = false;
		workItemType = Guid.Empty;
		try
		{
			flag = SPWorkItemCollection.DoesUserHaveWorkItems(userId, mySiteHost.ID, mySiteHost.ContentDatabase, out var existingWorkItemTypes, Microsoft.Office.Server.UserProfiles.InteractiveMySiteInstantiationWorkItemJobDefinition.GetWorkItemTypeGuid(), Microsoft.Office.Server.UserProfiles.SecondInteractiveMySiteInstantiationWorkItemJobDefinition.GetWorkItemTypeGuid(), Microsoft.Office.Server.UserProfiles.NonInteractiveMySiteInstantiationWorkItemJobDefinition.GetWorkItemTypeGuid());
			if (flag && existingWorkItemTypes.Count > 0)
			{
				workItemType = existingWorkItemTypes[0];
				if (existingWorkItemTypes.Count > 1)
				{
					ULS.SendTraceTag(5330655u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "User has more than one my site instantiation work item in the queue. My site host = {0} . User id = {1} .", mySiteHost.Url, userId);
				}
			}
			return flag;
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(7463313u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "Swallowing SQLException that occurred when trying to see if user already has a pending request: {0}", ex.ToString());
			return flag;
		}
	}

	private static void IncrementQueuePerfCounter(QueuePerfCounterType perfCounterType, Guid workItemtype, long value)
	{
		try
		{
			string key = string.Format(CultureInfo.InvariantCulture, QueueCountersKeyFormat, new object[2] { workItemtype, perfCounterType });
			PCID pcid = QueuePerfCounters[key];
			ULS.PerfmonIncrement(pcid, value);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(3981473u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "Exception incrementing performance counter for queue : {0} . Value: {1}, Type:{2}. Exception: {3}", workItemtype, value, perfCounterType.ToString(), ex.ToString());
		}
	}

	private static T DeserializeObjectFromBinary<T>(byte[] binaryPayload)
	{
		if (binaryPayload == null)
		{
			throw new ArgumentNullException("binaryPayload");
		}
		IFormatter formatter = new BinaryFormatter();
		using MemoryStream serializationStream = new MemoryStream(binaryPayload);
		Type[] allowList = new Type[1] { typeof(T) };
		if (!Microsoft.Office.Server.Security.SafeSerialization.IsSafeBinaryFormatterStreamWithAllowList(serializationStream, allowList))
		{
			string text = "Unexpected types found in serialized blob. Expected type is: " + typeof(T).ToString();
			ULS.SendTraceTag(4485637u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, text);
			throw new InvalidOperationException(text);
		}
		object obj = formatter.Deserialize(serializationStream);
		return (T)obj;
	}

	internal static bool IsRetryableException(Exception ex)
	{
		Exception ex2 = ex;
		Microsoft.Office.Server.SiteProvisioning.SiteProvisioningException ex3 = ex2 as Microsoft.Office.Server.SiteProvisioning.SiteProvisioningException;
		while (ex2 != null)
		{
			if (ex2 is SecurityException || ex2 is NotSupportedException || ex2 is PersonalSiteNamingConflictException || ex2 is PersonalSiteCreateConfigurationException)
			{
				return false;
			}
			if (ex3 != null)
			{
				return ex3.IsRetryable;
			}
			ex2 = ex2.InnerException;
			ex3 = ex2 as Microsoft.Office.Server.SiteProvisioning.SiteProvisioningException;
		}
		return true;
	}

	internal static IEnumerable<string> CreatePersonalSiteBulkEnqueue(Uri mySiteHostUrl, UserProfileManager userProfileManager, IEnumerable<string> emailIDs)
	{
		SPReliabilityMonitor monitor = new SPReliabilityMonitor("SiteInstantiationJob:CreatePersonalSiteBulkEnqueue", 6146003u, 6146011u, 6146010u);
		try
		{
			if (mySiteHostUrl == null)
			{
				monitor.ExpectedFailure(6146004u, "null mysite host url");
				throw new ArgumentNullException("mySiteHostUrl");
			}
			if (userProfileManager == null)
			{
				monitor.ExpectedFailure(6146005u, "null userProfileManager");
				throw new ArgumentNullException("userProfileManager");
			}
			if (emailIDs == null)
			{
				monitor.ExpectedFailure(6146006u, "null emailIDs");
				throw new ArgumentNullException("emailIdDs");
			}
			if (!userProfileManager.IsProfileAdmin && !userProfileManager.IsAppProfileAdmin)
			{
				monitor.ExpectedFailure(6146007u, "User does not have admin rights.");
				ULS.SendTraceTag(4571722u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "MySiteInstantiationHelper::CreatePersonalSiteBulkEnqueue: Current user '{0}' does not have My site host admin rights to queue personal sites creation on : {1}", userProfileManager.strCurrentAccountName, mySiteHostUrl);
				throw new UnauthorizedAccessException();
			}
			List<string> failedUsers = new List<string>();
			int emailIDsCount = 0;
			int blankIDsCount = 0;
			string email = "";
			SPSecurity.RunWithElevatedPrivileges(checked(delegate
			{
				SPSite mySiteHostElev = new SPSite(mySiteHostUrl.ToString());
				try
				{
					foreach (string emailID in emailIDs)
					{
						if (!string.IsNullOrWhiteSpace(emailID))
						{
							email = emailID.Trim();
							emailIDsCount++;
							UserProfile profile = null;
							try
							{
								try
								{
									profile = GetUserProfileForUser(userProfileManager, email, mySiteHostElev.RootWeb);
								}
								catch (SPException ex)
								{
									monitor.UnexpectedFailure(ex);
									ULS.SendTraceTag(6370835u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "MySiteInstantiationHelper::CreatePersonalSiteBulkEnqueue: SPException while getting user profile: '{0}'.", ex.Message);
									throw;
								}
								if (profile == null)
								{
									monitor.ExpectedFailure(6146008u, "InvalidOperationException.");
									ULS.SendTraceTag(6146009u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "MySiteInstantiationHelper::CreatePersonalSiteBulkEnqueue: InvalidOperationException while queuing Bulk MySite instantiation for: '{0}'.", email);
									throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "[Enque rejected] MySiteInstantiationHelper::CreatePersonalSiteBulkEnqueue returned false. Could not get or create UserProfile for email: '{0}' for MY Site Host's [{1}].", new object[2] { email, mySiteHostElev.Url }));
								}
								Microsoft.Office.Server.UserProfiles.Helpers.RunWithUserProfileIdAsCorrelation(profile.ID, delegate
								{
									SPSite personalSite = profile.PersonalSite;
									try
									{
										if (personalSite != null && personalSite.RootWeb.Provisioned)
										{
											ULS.SendTraceTag(4571723u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "[Enqueue rejected] MySiteInstantiationHelper::CreatePersonalSiteBulkEnqueue: Not queuing Bulk MySite instantiation for: '{0}' since the user already has a personal site.", email);
										}
										else if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GeneralSiteProvPhase1) && VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GeneralSiteProvPhase2))
										{
											Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager mySiteInstantiationManager = new Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager(new Microsoft.Office.Server.UserProfiles.MySiteProvisioningContext(profile)
											{
												RootSite = mySiteHostElev
											});
											mySiteInstantiationManager.EnqueueWorkItem(isInteractive: false, out var _);
										}
										else
										{
											AddWorkItemElev(profile, isInteractive: false, mySiteHostElev);
										}
									}
									finally
									{
										personalSite?.Dispose();
									}
								});
							}
							catch (Exception ex2)
							{
								monitor.UnexpectedFailure(ex2);
								ULS.SendTraceTag(4571724u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "MySiteInstantiationHelper::CreatePersonalSiteBulkEnqueue: Exception occured: '{0}' UserProfile ID: {1}. Error Message: {2}", email, (profile != null) ? profile.ID.ToString() : string.Empty, ex2.ToString());
								failedUsers.Add(email);
							}
						}
						else
						{
							blankIDsCount++;
						}
					}
				}
				finally
				{
					if (mySiteHostElev != null)
					{
						((IDisposable)mySiteHostElev).Dispose();
					}
				}
			}));
			monitor.Success();
			ULS.SendTraceTag(5022235u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "MySiteInstantiationHelper::CreatePersonalSiteBulkEnqueue: Url: '{0}', input users count: {1}, failed users count: {2}, empty user IDs: {3}.", mySiteHostUrl, emailIDsCount, failedUsers.Count, blankIDsCount);
			return failedUsers;
		}
		finally
		{
			if (monitor != null)
			{
				((IDisposable)monitor).Dispose();
			}
		}
	}

	private static UserProfile GetUserProfileForUser(UserProfileManager userProfileManager, string userName, SPWeb web)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SiteInstantiationJob:GetUserProfile", 6146012u, 6146016u, 6146017u, userName, Guid.Empty);
		if (userProfileManager == null)
		{
			sPReliabilityMonitor.ExpectedFailure(6146013u, "null UserProfileManage");
			throw new ArgumentNullException("userProfileManager");
		}
		if (string.IsNullOrEmpty(userName))
		{
			sPReliabilityMonitor.ExpectedFailure(6146014u, "null UserName");
			throw new ArgumentNullException("userName");
		}
		if (web == null)
		{
			sPReliabilityMonitor.ExpectedFailure(6146015u, "null web");
			throw new ArgumentNullException("web");
		}
		UserProfile userProfile = null;
		string text = userName;
		try
		{
			using (new SPMonitoredScope("SiteInstantiationJob:GetUserProfile", 15000u, new SPExecutionTimeCounter(), new SPSqlQueryCounter()))
			{
				text = Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager.GetEncodedUserClaim(userName, web);
				if (text == null)
				{
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6566167u), "Unable to get claims encoded token");
					throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, "GetUserProfileForUser: Unable to get claims encoded token for email: {0}, mySiteHost: {1}", new object[2] { userName, web.Url }));
				}
				userProfile = userProfileManager.GetUserProfile(text);
			}
		}
		catch (UserNotFoundException)
		{
			ULS.SendTraceTag(4571725u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "MySiteInstantiationHelper::GetUserProfileForUser: UserProfile not found for: '{0}'. Trying to create one now...", userName);
			try
			{
				userProfile = userProfileManager.CreateUserProfile(text);
			}
			catch (UserExistsException)
			{
				userProfile = userProfileManager.GetUserProfile(text);
			}
		}
		if (userProfile != null)
		{
			sPReliabilityMonitor.Success();
		}
		else
		{
			sPReliabilityMonitor.UnexpectedFailure("UserNotFoundException");
		}
		return userProfile;
	}

	internal static void RecordWorkItemPerformance(Microsoft.Office.Server.UserProfiles.SiteProvisioningTimerJobContext timerJobCtx)
	{
		DateTime utcNow = DateTime.UtcNow;
		double num = utcNow.Subtract(timerJobCtx.WorkItem.Created).TotalSeconds;
		if (num < 0.0)
		{
			num = 0.0;
		}
		ULS.SendTraceTag(7632224u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "[Processing] Starting SiteInstantiationJob:RecordWorkItemPerformance for prov manager ID ({9}) for user: ({0}) on timer ({1}) guid ({2}) on content db ({3}) ({4}). This item was in the queue for current(UTC'{5}') - Created(UTC'{6}') = ({7}) seconds. DeliveryTime(UTC'{8}')", timerJobCtx.User.LoginName, timerJobCtx.DisplayName, timerJobCtx.WorkItem.Type, timerJobCtx.WorkItemCollection.ContentDatabase.Name, timerJobCtx.WorkItemCollection.ContentDatabase.Id, utcNow, timerJobCtx.WorkItem.Created, num, timerJobCtx.WorkItem.DeliveryDate, timerJobCtx.WorkItem.SubType);
		IncrementQueuePerfCounter(QueuePerfCounterType.QueueWaitTime, timerJobCtx.WorkItem.Type, checked((long)num));
		IncrementQueuePerfCounter(QueuePerfCounterType.QueueWaitTimeBase, timerJobCtx.WorkItem.Type, 100L);
	}
}
