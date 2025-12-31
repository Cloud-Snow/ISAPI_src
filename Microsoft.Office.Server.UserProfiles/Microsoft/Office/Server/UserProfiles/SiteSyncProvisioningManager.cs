using System;
using System.Collections.Generic;
using System.Globalization;
using System.Threading;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.SiteProvisioning;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

internal static class SiteSyncProvisioningManager
{
	private class MySiteSyncProvisioningContext
	{
		public UserProfile UserProfile { get; set; }

		public SPWorkItem WorkItem { get; set; }

		public SPWorkItemCollection WorkItemCollection { get; set; }

		public Guid WorkItemType { get; set; }

		public SPUser User { get; set; }

		public Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState State { get; set; }

		public SPContentDatabase ContentDatabase { get; set; }
	}

	private const uint SiteSyncProvisioningThreshold = 1u;

	private const uint SiteSyncProvisioningWaitTime = 5u;

	private const int ErrorCodeNotEnoughQuota = -2147023080;

	private static int numberOfConcurrentSiteCreations = 0;

	private static List<Guid> workItemTypes = new List<Guid>
	{
		Microsoft.Office.Server.UserProfiles.InteractiveMySiteInstantiationWorkItemJobDefinition.GetWorkItemTypeGuid(),
		Microsoft.Office.Server.UserProfiles.SecondInteractiveMySiteInstantiationWorkItemJobDefinition.GetWorkItemTypeGuid(),
		Microsoft.Office.Server.UserProfiles.NonInteractiveMySiteInstantiationWorkItemJobDefinition.GetWorkItemTypeGuid()
	};

	internal static bool CreatePersonalSite(UserProfile userProfile, Guid workItemType, out Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState result)
	{
		ULS.SendTraceTag(5330656u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "MySiteSyncProvisioningManager:CreatePersonalSite: My site sync provisioning request for User:'{0}'. WorkItemType = [{1}]", userProfile.AccountName, workItemType);
		bool result2 = false;
		result = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.Creating;
		MySiteSyncProvisioningContext mySiteSyncProvisioningContext = new MySiteSyncProvisioningContext();
		mySiteSyncProvisioningContext.UserProfile = userProfile;
		mySiteSyncProvisioningContext.WorkItemType = workItemType;
		MySiteSyncProvisioningContext mySiteSyncProvisioningContext2 = mySiteSyncProvisioningContext;
		if (CanStartMySiteCreation(mySiteSyncProvisioningContext2))
		{
			result2 = true;
			ProcessWorkItem(mySiteSyncProvisioningContext2);
			result = mySiteSyncProvisioningContext2.State;
		}
		else
		{
			result = mySiteSyncProvisioningContext2.State;
		}
		return result2;
	}

	internal static bool DequeueWorkItem(Microsoft.Office.Server.SiteProvisioning.SiteProvisioningContext provCtx, Guid workItemType, out Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState result, out Microsoft.Office.Server.UserProfiles.SiteProvisioningTimerJobContext timerJobCtx)
	{
		ULS.SendTraceTag(7463324u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "SiteSyncProvisioningManager:DequeueWorkItem: site sync provisioning request for User:'{0}'. WorkItemType = [{1}] Prov manager ({2}) '{3}'", provCtx.Owner, workItemType, provCtx.ManagerType.GUID, provCtx.ManagerType.Name);
		result = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.Creating;
		bool result2 = CanStartSiteCreation(provCtx, workItemType, ref result, out timerJobCtx);
		provCtx.TimerJobContext = timerJobCtx;
		return result2;
	}

	private static void ProcessWorkItem(MySiteSyncProvisioningContext context)
	{
		Microsoft.Office.Server.UserProfiles.Helpers.RunWithUserProfileIdAsCorrelation(context.UserProfile.ID, delegate
		{
			try
			{
				SPSecurity.RunWithElevatedPrivileges(delegate
				{
					ProcessWorkItemElevated(context);
				});
			}
			catch
			{
				context.State = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.NonRetryableException;
				ULS.SendTraceWithCallStackTag(5330657u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "MySiteSyncProvisioningManager:ProcessWorkItem: Exception while processing the work item for: '{0}'.", context.User.LoginName);
			}
			finally
			{
				OnWorkItemProcessed();
			}
		});
	}

	private static void ProcessWorkItemElevated(MySiteSyncProvisioningContext context)
	{
		using SPSite sPSite = new SPSite(context.UserProfile.MakeAbsolutePersonalSiteHostUrl());
		SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("MySiteSyncProvisioningManager:ProcessWorkItemElevated", 5330658u, 5330689u, 5330690u, context.UserProfile.AccountName, default(Guid));
		try
		{
			ULS.PerfmonIncrement(PCID.SynchronousRequestsCount, 1L);
			using SPMonitoredScope scope = new SPMonitoredScope("MySiteSyncProvisioningManager: ProcessWorkItemElevated", 15000u, new SPExecutionTimeCounter(), new SPSqlQueryCounter());
			ULS.SendTraceTag(5330659u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "MySiteSyncProvisioningManager:ProcessWorkItemElevated: Started processing work item for: '{0}'.", context.User.LoginName);
			Microsoft.Office.Server.UserProfiles.SiteProvisioningTimerJobContext siteProvisioningTimerJobContext = new Microsoft.Office.Server.UserProfiles.SiteProvisioningTimerJobContext();
			siteProvisioningTimerJobContext.ContentDatabase = context.ContentDatabase;
			siteProvisioningTimerJobContext.DisplayName = "MySiteSyncProvisioning";
			siteProvisioningTimerJobContext.RootSite = sPSite;
			siteProvisioningTimerJobContext.User = context.User;
			siteProvisioningTimerJobContext.WorkItem = context.WorkItem;
			siteProvisioningTimerJobContext.WorkItemCollection = context.WorkItemCollection;
			siteProvisioningTimerJobContext.UserProfile = context.UserProfile;
			Microsoft.Office.Server.UserProfiles.SiteProvisioningTimerJobContext timerJobCtx = siteProvisioningTimerJobContext;
			Microsoft.Office.Server.UserProfiles.SiteInstantiationWorkItemJobDefinition.ProcessWorkItem(timerJobCtx);
			context.State = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.Created;
			ULS.PerfmonIncrement(PCID.SynchronousRequestsSuccessCount, 1L);
			ULS.PerfmonSet(PCID.SynchronousRequestsSuccessProcessingTime, Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager.GetExecutionTime(scope));
			ULS.SendTraceTag(7632225u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "MySiteSyncProvisioningManager:ProcessWorkItemElevated: Successfully created the personal site for: '{0}', site creation attempt: [{1}].", context.User.LoginName, context.UserProfile.PersonalSiteNumberOfRetries);
			sPReliabilityMonitor.Success();
		}
		catch (Exception ex)
		{
			sPReliabilityMonitor.UnexpectedFailure(ex);
			ULS.PerfmonIncrement(PCID.SynchronousRequestsFailureCount, 1L);
			ULS.SendTraceWithCallStackTag(5330691u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "MySiteSyncProvisioningManager:ProcessWorkItemElevated: Exception while processing the work item for: '{0}', site creation attempt: [{1}].", context.User.LoginName, context.UserProfile.PersonalSiteNumberOfRetries);
			if (Microsoft.Office.Server.UserProfiles.SiteInstantiationWorkItemJobDefinition.WorkItemErrorProcessor(context.WorkItem, ex, context.User, sPSite))
			{
				context.WorkItemCollection.SubCollection(sPSite, sPSite.RootWeb, 0u, 1u).RevertInProgressWorkItem(context.WorkItem.Id);
				context.State = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.RetryableException;
				ULS.SendTraceTag(7632226u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "MySiteSyncProvisioningManager:ProcessWorkItemElevated: Work item for: '{0}' is put back into the queue as it failed.", context.User.LoginName);
			}
			else
			{
				context.WorkItemCollection.SubCollection(sPSite, sPSite.RootWeb, 0u, 1u).DeleteWorkItem(context.WorkItem.Id);
				context.State = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.NonRetryableException;
				ULS.SendTraceTag(7632227u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "MySiteSyncProvisioningManager:ProcessWorkItemElevated: Work item for: '{0}' is removed as it failed and it is not a retryable exception.", context.User.LoginName);
			}
		}
		finally
		{
			sPReliabilityMonitor.Dispose();
		}
	}

	private static bool CanStartSiteCreation(Microsoft.Office.Server.SiteProvisioning.SiteProvisioningContext provCtx, Guid workItemType, ref Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState syncProvState, out Microsoft.Office.Server.UserProfiles.SiteProvisioningTimerJobContext timerJobCtx)
	{
		timerJobCtx = null;
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("SiteSyncProvisioningManager:CanStartSiteCreation", 5330695u, 5330697u, 5330698u, provCtx.Owner, default(Guid));
		uint siteSyncProvisioningThreshold = GetSiteSyncProvisioningThreshold();
		if (numberOfConcurrentSiteCreations < siteSyncProvisioningThreshold)
		{
			syncProvState = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.NoSiteMaster;
			using (new SPSite(provCtx.RootSiteUri.ToString()))
			{
				if (TryCheckIfSiteMasterExists(provCtx.RootSite, provCtx.DesiredAbsoluteUri.ToString(), provCtx.WebTemplate, checked((uint)provCtx.Lcid), provCtx.CompatibilityLevel, out var contentDatabase))
				{
					ULS.SendTraceTag(7463328u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "SiteSyncProvisioningManager:CanStartSiteCreation: Selected database for site creation: [{0}]. Root site database: [{1}].", contentDatabase.Name, provCtx.RootSite.ContentDatabase.Name);
					provCtx.ContentDatabase = contentDatabase;
					SPUser sPUser = SetUserInContext(provCtx, provCtx.RootSite);
					if (Interlocked.Increment(ref numberOfConcurrentSiteCreations) <= siteSyncProvisioningThreshold)
					{
						ULS.SendTraceTag(7463329u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "SiteSyncProvisioningManager:CanStartSiteCreation: Attempting to get work item to start sync provisioning for User:'{0}'.", provCtx.Owner);
						try
						{
							timerJobCtx = GetWorkItemForSite(provCtx, sPUser, workItemType);
							if (timerJobCtx.WorkItem == null)
							{
								string serverRelativeUrl = Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.GetServerRelativeUrl(provCtx.DesiredAbsoluteUri);
								if (Microsoft.Office.Server.UserProfiles.SiteInstantiationWorkItemJobDefinition.HasPendingRequestInQueue(provCtx.RootSite, hasUserId: true, sPUser.ID, provCtx.ManagerType.GUID, serverRelativeUrl, out var workItemType2))
								{
									syncProvState = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.Creating;
									sPReliabilityMonitor.Success();
									ULS.SendTraceTag(7463330u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "SiteSyncProvisioningManager:CanStartSiteCreation: Work item already in progress for user: [{0}]. WorkItemType: [{1}]", provCtx.Owner, workItemType2);
								}
								else
								{
									syncProvState = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.NoWorkItemFound;
									sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7649358u), "NoWorkItemFound");
									ULS.SendTraceTag(7463331u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "SiteSyncProvisioningManager:CanStartSiteCreation: No work item found for user '{0}'.", provCtx.Owner);
								}
								OnWorkItemProcessed();
							}
						}
						catch (Exception ex)
						{
							sPReliabilityMonitor.UnexpectedFailure(ex);
							syncProvState = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.RetryableException;
							OnWorkItemProcessed();
							ULS.SendTraceTag(7463360u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "SiteSyncProvisioningManager:CanStartSiteCreation: Failed to get work item for user '{0}' for prov manager ({1}) '{2}'. Error Message: {3}", provCtx.Owner, provCtx.ManagerType.GUID, provCtx.ManagerType.Name, ex.ToString());
							throw;
						}
					}
					else
					{
						sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7649359u), "ThresholdReached");
						Interlocked.Decrement(ref numberOfConcurrentSiteCreations);
						syncProvState = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.ThresholdReached;
						OnThresholdReached(provCtx.Owner, provCtx.ManagerType);
					}
				}
				else
				{
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7649360u), "NoSiteMaster");
					ULS.SendTraceTag(7463361u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "SiteSyncProvisioningManager:CanStartSiteCreation: Site master not found or invalid. Skipping sync provisioning for User:'{0}'. Content database: [{1}] Prov manager ({2}) '{3}'", provCtx.Owner, (contentDatabase != null) ? contentDatabase.Name : string.Empty, provCtx.ManagerType.GUID, provCtx.ManagerType.Name);
					if (contentDatabase == null)
					{
						syncProvState = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.NoDatabaseAvailable;
					}
					if (VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.GeneralSiteProvSiteMaster) && contentDatabase != null)
					{
						try
						{
							ULS.SendTraceTag(8717964u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.Medium, "SiteSyncProvisioningManager: Site master being queued for creation");
							provCtx.CreateWithoutSiteMaster = true;
							Microsoft.Office.Server.SiteProvisioning.SiteMasterProvisioningManager siteMasterProvisioningManager = new Microsoft.Office.Server.SiteProvisioning.SiteMasterProvisioningManager(provCtx.WebTemplate, provCtx.Lcid, provCtx.CompatibilityLevel, contentDatabase, provCtx.RootSiteUri);
							siteMasterProvisioningManager.EnqueueWorkItem();
						}
						catch (Exception)
						{
						}
					}
				}
			}
		}
		else
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7649361u), "ThresholdReached");
			syncProvState = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.ThresholdReached;
			OnThresholdReached(provCtx.Owner, provCtx.ManagerType);
		}
		return timerJobCtx != null && timerJobCtx.WorkItem != null;
	}

	private static bool CanStartMySiteCreation(MySiteSyncProvisioningContext context)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("MySiteSyncProvisioningManager:CanStartMySiteCreation", 5330695u, 5330697u, 5330698u, context.UserProfile.AccountName, default(Guid));
		uint siteSyncProvisioningThreshold = GetSiteSyncProvisioningThreshold();
		if (numberOfConcurrentSiteCreations < siteSyncProvisioningThreshold)
		{
			context.State = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.NoSiteMaster;
			using SPSite sPSite = new SPSite(context.UserProfile.MakeAbsolutePersonalSiteHostUrl());
			string personalSiteOptimisticRelativeUrl = context.UserProfile.GetPersonalSiteOptimisticRelativeUrl(bCollision: false);
			string personalSiteFullUrl = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureNoTrailingSlash(context.UserProfile.MakePersonalSiteUrl(sPSite.Url, personalSiteOptimisticRelativeUrl));
			if (TryCheckIfSiteMasterExists(sPSite, personalSiteFullUrl, out var contentDatabase))
			{
				ULS.SendTraceTag(5838303u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "MySiteSyncProvisioningManager:CanStartMySiteCreation: Selected database for personal site creation: [{0}]. My site host database: [{1}].", contentDatabase.Name, sPSite.ContentDatabase.Name);
				context.ContentDatabase = contentDatabase;
				context.User = null;
				SetUserInContext(context, sPSite);
				if (context.User != null)
				{
					if (Interlocked.Increment(ref numberOfConcurrentSiteCreations) <= siteSyncProvisioningThreshold)
					{
						ULS.SendTraceTag(5330694u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "MySiteSyncProvisioningManager:CanStartMySiteCreation: Attempting to get work item to start sync provisioning for User:'{0}'.", context.UserProfile.AccountName);
						try
						{
							context.WorkItem = GetWorkItemForUser(context, sPSite);
							if (context.WorkItem == null)
							{
								if (Microsoft.Office.Server.UserProfiles.SiteInstantiationWorkItemJobDefinition.HasPendingRequestInQueue(sPSite, context.User.ID, out var workItemType))
								{
									context.State = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.Creating;
									sPReliabilityMonitor.Success();
									ULS.SendTraceTag(6158095u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "MySiteSyncProvisioningManager:CanStartMySiteCreation: Work item already in progress for user: [{0}]. WorkItemType: [{1}]", context.UserProfile.AccountName, workItemType);
								}
								else
								{
									context.State = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.NoWorkItemFound;
									sPReliabilityMonitor.ExpectedFailure(6158096u, "NoWorkItemFound");
									ULS.SendTraceTag(5330696u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "MySiteSyncProvisioningManager:CanStartMySiteCreation: No work item found for user '{0}'.", context.UserProfile.AccountName);
								}
								OnWorkItemProcessed();
							}
						}
						catch (Exception ex)
						{
							sPReliabilityMonitor.UnexpectedFailure(ex);
							OnWorkItemProcessed();
							context.State = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.RetryableException;
							ULS.SendTraceTag(5330699u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "MySiteSyncProvisioningManager:CanStartMySiteCreation: Failed to get work item for user '{0}'. Error Message: {1}", context.UserProfile.AccountName, ex.ToString());
							throw;
						}
					}
					else
					{
						sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6566212u), "ThresholdReached");
						Interlocked.Decrement(ref numberOfConcurrentSiteCreations);
						context.State = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.ThresholdReached;
						OnThresholdReached(context.UserProfile.AccountName, null);
					}
				}
			}
			else
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6566213u), "NoSiteMaster");
				ULS.SendTraceTag(5330700u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "MySiteSyncProvisioningManager:CanStartMySiteCreation: Site master not found or invalid. Skipping sync provisioning for User:'{0}'. Content database: [{1}]", context.UserProfile.AccountName, (contentDatabase != null) ? contentDatabase.Name : string.Empty);
				if (contentDatabase == null)
				{
					context.State = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.NoDatabaseAvailable;
				}
			}
		}
		else
		{
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6566214u), "ThresholdReached");
			context.State = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.ThresholdReached;
			OnThresholdReached(context.UserProfile.AccountName, null);
		}
		return context.WorkItem != null;
	}

	private static bool TryCheckIfSiteMasterExists(SPSite mySiteHost, string personalSiteFullUrl, out SPContentDatabase contentDatabase)
	{
		bool result = false;
		contentDatabase = null;
		try
		{
			result = Microsoft.Office.Server.UserProfiles.MySiteInstantiationManager.PersonalSiteInstantiationContext.DoesSiteMasterExist(mySiteHost, personalSiteFullUrl, out contentDatabase);
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(7632256u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ex, "SiteSyncProvisioningManager:TryCheckIfSiteMasterExists() Exception while checking if site master is valid. My site host: [{0}]", mySiteHost.Url);
		}
		return result;
	}

	private static bool TryCheckIfSiteMasterExists(SPSite rootSite, string siteAbsoluteUrl, string webTemplate, uint lcid, int compatibilityLevel, out SPContentDatabase contentDatabase)
	{
		if (lcid == 0)
		{
			throw new ArgumentOutOfRangeException("lcid");
		}
		if (compatibilityLevel == 0)
		{
			throw new ArgumentOutOfRangeException("compatibilityLevel");
		}
		bool result = false;
		contentDatabase = null;
		try
		{
			contentDatabase = rootSite.WebApplication.Sites.GetContentDatabaseForSiteCreation(rootSite.SiteSubscription, useHostHeaderAsSiteName: false, new Uri(siteAbsoluteUrl));
			if (contentDatabase != null)
			{
				result = contentDatabase.DoesSiteMasterExist(webTemplate, lcid, compatibilityLevel);
			}
			else
			{
				ULS.SendTraceTag(7632214u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "SiteSyncProvisioningManager:TryCheckIfSiteMasterExists: No content database found. Root site: [{0}].", rootSite.Url);
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(7632257u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ex, "SiteSyncProvisioningManager:TryCheckIfSiteMasterExists() Exception while checking if site master is valid. My site host: [{0}]", rootSite.Url);
		}
		return result;
	}

	internal static SPUser SetUserInContext(Microsoft.Office.Server.SiteProvisioning.SiteProvisioningContext provCtx, SPSite rootSite)
	{
		SPUser user = null;
		try
		{
			Microsoft.Office.Server.UserProfiles.Helpers.RunWithAllowUnsafeUpdates(rootSite.RootWeb, delegate(SPWeb web)
			{
				user = web.EnsureUser(provCtx.Owner);
			});
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(5611800u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "SiteSyncProvisioningManager:SetUserInContext: Failed to ensure user. User name:'{0}'. Error Message: {1}", provCtx.Owner, ex.ToString());
			if (ex.ErrorCode == -2147023080)
			{
				throw new Microsoft.Office.Server.SiteProvisioning.SiteProvisioningException(Microsoft.Office.Server.SiteProvisioning.SiteProvisioningExceptionType.NoUserInRootSite, ex, "SiteSyncProvisioningManager:SetUserInContext: Failed to ensure user.", isRetryable: false);
			}
			throw;
		}
		return user;
	}

	private static void SetUserInContext(MySiteSyncProvisioningContext context, SPSite mySiteHost)
	{
		try
		{
			Microsoft.Office.Server.UserProfiles.Helpers.RunWithAllowUnsafeUpdates(mySiteHost.RootWeb, delegate(SPWeb web)
			{
				context.User = web.EnsureUser(context.UserProfile.AccountName);
			});
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(7463363u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "MySiteSyncProvisioningManager:SetUserInContext: Failed to ensure user. User name:'{0}'. Error Message: {1}", context.UserProfile.AccountName, ex.ToString());
			if (ex.ErrorCode == -2147023080)
			{
				context.State = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.NonRetryableException;
				return;
			}
			throw;
		}
	}

	private static SPWorkItem GetWorkItemForUser(MySiteSyncProvisioningContext context, SPSite mySiteHost)
	{
		SPWorkItem sPWorkItem = null;
		using (new SPMonitoredScope("MySiteSyncProvisioningManager:GetWorkItemForUser", 15000u, new SPExecutionTimeCounter(), new SPSqlQueryCounter()))
		{
			Guid siteSubscriptionID = ((mySiteHost.SiteSubscription != null) ? ((Guid)mySiteHost.SiteSubscription.Id) : Guid.Empty);
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("MySiteSyncProvisioningManager:GetWorkItemForUser", 6146066u, 6146067u, 6566215u, context.UserProfile.AccountName, siteSubscriptionID);
			if (workItemTypes.Exists((Guid x) => x == context.WorkItemType))
			{
				context.WorkItemCollection = new SPWorkItemCollection(mySiteHost, context.WorkItemType, context.User.ID);
				context.WorkItemCollection.ProcessingBatchSize = 1;
				context.WorkItemCollection.ProcessingThrottle = checked((int)GetSiteSyncProvisioningDBThrottle());
				if (context.WorkItemCollection.Count > 0)
				{
					sPWorkItem = context.WorkItemCollection[0];
					ULS.SendTraceTag(5330701u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "MySiteSyncProvisioningManager:GetWorkItemForUser: Dequeued work item for user. Id :'{0}' . Type : {1} . User : {2}", sPWorkItem.Id, sPWorkItem.Type, context.UserProfile.AccountName);
					sPReliabilityMonitor.Success();
				}
			}
			else
			{
				ULS.SendTraceTag(6149794u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "MySiteSyncProvisioningManager:GetWorkItemForUser: Invalid work item type = [{0}]", context.WorkItemType);
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6566216u), string.Format(CultureInfo.InvariantCulture, "Invalid work item type = [{0}]", new object[1] { context.WorkItemType }));
			}
		}
		return sPWorkItem;
	}

	private static Microsoft.Office.Server.UserProfiles.SiteProvisioningTimerJobContext GetWorkItemForSite(Microsoft.Office.Server.SiteProvisioning.SiteProvisioningContext provCtx, SPUser workItemUser, Guid workItemType)
	{
		SPWorkItem sPWorkItem = null;
		SPWorkItemCollection sPWorkItemCollection = null;
		string displayName = "MySiteSyncProvisioning";
		using (new SPMonitoredScope("MySiteSyncProvisioningManager:GetWorkItemForUser", 15000u, new SPExecutionTimeCounter(), new SPSqlQueryCounter()))
		{
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("MySiteSyncProvisioningManager:GetWorkItemForUser", 6146066u, 6146067u, 6566215u, provCtx.Owner, (provCtx.RootSite.SiteSubscription != null) ? ((Guid)provCtx.RootSite.SiteSubscription.Id) : Guid.Empty);
			if (workItemTypes.Exists((Guid x) => x == workItemType))
			{
				string serverRelativeUrl = Microsoft.Office.Server.SiteProvisioning.SiteProvisioningUtility.GetServerRelativeUrl(provCtx.DesiredAbsoluteUri);
				try
				{
					sPWorkItemCollection = new SPWorkItemCollection(provCtx.RootSite, workItemType, workItemUser.ID, provCtx.ManagerType.GUID, serverRelativeUrl);
				}
				catch (NotSupportedException ex)
				{
					bool? flag = ex.Data["GetWorkItemsWithPayloadNotSupported"] as bool?;
					if (flag.HasValue && flag.Value)
					{
						ULS.SendTraceTag(7463364u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "GetWorkItemsWithPayload is not supported by this DB yet. Falling back to old query.");
						sPWorkItemCollection = new SPWorkItemCollection(provCtx.RootSite, workItemType, workItemUser.ID);
					}
				}
				sPWorkItemCollection.ProcessingBatchSize = 1;
				sPWorkItemCollection.ProcessingThrottle = checked((int)GetSiteSyncProvisioningDBThrottle());
				if (sPWorkItemCollection.Count > 0)
				{
					sPWorkItem = sPWorkItemCollection[0];
					ULS.SendTraceTag(7463365u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "MySiteSyncProvisioningManager:GetWorkItemForUser: Dequeued work item for user. Id :'{0}' . Type : {1} . User : {2}", sPWorkItem.Id, sPWorkItem.Type, provCtx.Owner);
					sPReliabilityMonitor.Success();
				}
			}
			else
			{
				ULS.SendTraceTag(7463366u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Unexpected, "MySiteSyncProvisioningManager:GetWorkItemForUser: Invalid work item type = [{0}]", workItemType);
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7463367u), string.Format(CultureInfo.InvariantCulture, "Invalid work item type = [{0}]", new object[1] { workItemType }));
			}
		}
		Microsoft.Office.Server.UserProfiles.SiteProvisioningTimerJobContext siteProvisioningTimerJobContext = new Microsoft.Office.Server.UserProfiles.SiteProvisioningTimerJobContext();
		siteProvisioningTimerJobContext.DisplayName = displayName;
		siteProvisioningTimerJobContext.WorkItem = sPWorkItem;
		siteProvisioningTimerJobContext.WorkItemCollection = sPWorkItemCollection;
		siteProvisioningTimerJobContext.User = workItemUser;
		return siteProvisioningTimerJobContext;
	}

	internal static void OnWorkItemProcessed()
	{
		Interlocked.Decrement(ref numberOfConcurrentSiteCreations);
	}

	private static void OnThresholdReached(string owner, Type managerType)
	{
		ULS.SendTraceTag(7632258u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.High, "SiteSyncProvisioningManager:CanStartSiteCreation: Max number of site creations has been reached. Skipping sync provisioning for User:'{0}'. Prov manager ({1}) '{2}'", owner, (managerType == null) ? string.Empty : managerType.GUID.ToString(), (managerType == null) ? string.Empty : managerType.Name);
	}

	internal static uint GetSiteSyncProvisioningThreshold()
	{
		uint result = 1u;
		SPContext current = SPContext.Current;
		if (current != null && current.Site != null && current.Site.WebApplication != null)
		{
			result = current.Site.WebApplication.SyncSiteProvisioningThrottle;
		}
		return result;
	}

	internal static uint GetSiteSyncProvisioningWaitTime()
	{
		uint result = 5u;
		SPContext current = SPContext.Current;
		if (current != null && current.Site != null && current.Site.WebApplication != null)
		{
			result = current.Site.WebApplication.SyncSiteProvisioningWaitTime;
		}
		return result;
	}

	internal static uint GetSiteSyncProvisioningDBThrottle()
	{
		uint result = 0u;
		SPContext current = SPContext.Current;
		if (current != null && current.Site != null && current.Site.WebApplication != null)
		{
			result = current.Site.WebApplication.SyncSiteProvisioningDBThrottle;
		}
		return result;
	}

	internal static Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState HandleProvisioningException(Microsoft.Office.Server.SiteProvisioning.SiteProvisioningContext provCtx, Microsoft.Office.Server.UserProfiles.SiteProvisioningTimerJobContext timerJobCtx, Exception e)
	{
		Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState result;
		if (timerJobCtx == null || timerJobCtx.WorkItem == null)
		{
			ULS.SendTraceTag(7463369u, ULSCat.msoulscat_SiteProvisioning, ULSTraceLevel.High, "SiteProvisioningManager:HandleProvisioningException: Work item for '{0}' for prov manager ({1}) '{2}' failed to be retrieved. Exception: {3}", provCtx.Owner, provCtx.ManagerType.GUID, provCtx.ManagerType.Name, e.ToString());
			result = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.RetryableException;
		}
		else
		{
			bool? flag = null;
			try
			{
				if (provCtx.RootSite != null)
				{
					flag = provCtx.RootSite.RootWeb.AllowUnsafeUpdates;
					provCtx.RootSite.RootWeb.AllowUnsafeUpdates = true;
				}
				if (Microsoft.Office.Server.UserProfiles.SiteInstantiationWorkItemJobDefinition.WorkItemErrorProcessor(timerJobCtx.WorkItem, e, timerJobCtx.User, provCtx.RootSite))
				{
					timerJobCtx.WorkItemCollection.SubCollection(provCtx.RootSite, provCtx.RootSite.RootWeb, 0u, 1u).RevertInProgressWorkItem(timerJobCtx.WorkItem.Id);
					result = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.RetryableException;
					ULS.SendTraceTag(7463370u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "SiteProvisioningManager:HandleProvisioningException: Work item for: '{0}' for prov manager ({5}) '{6}' is put back into the queue as it failed. On retry attempt: {2} on Queue: [{3}], workitem Id: [{4}]. Error Message: {1}", provCtx.Owner, e.ToString(), provCtx.RetryCount, timerJobCtx.WorkItem.Type, timerJobCtx.WorkItem.Id, provCtx.ManagerType.GUID, provCtx.ManagerType.Name);
				}
				else
				{
					timerJobCtx.WorkItemCollection.SubCollection(provCtx.RootSite, provCtx.RootSite.RootWeb, 0u, 1u).DeleteWorkItem(timerJobCtx.WorkItem.Id);
					result = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.NonRetryableException;
					ULS.SendTraceTag(7463371u, ULSCat.msoulscat_SPS_PersonalSiteInstantiation, ULSTraceLevel.Medium, "SiteProvisioningManager:HandleProvisioningException: Work item for: '{0}' for prov manager ({5}) '{6}' is removed as it failed and it is not a retryable exception. On retry attempt: {2} on Queue: [{3}], workitem Id: [{4}]. Error Message: {1}", provCtx.Owner, e.ToString(), provCtx.RetryCount, timerJobCtx.WorkItem.Type, timerJobCtx.WorkItem.Id, provCtx.ManagerType.GUID, provCtx.ManagerType.Name);
				}
			}
			finally
			{
				if (flag.HasValue && provCtx.RootSite != null)
				{
					provCtx.RootSite.RootWeb.AllowUnsafeUpdates = flag.Value;
				}
			}
		}
		if (e is Microsoft.Office.Server.SiteProvisioning.SiteProvisioningException { ExceptionType: Microsoft.Office.Server.SiteProvisioning.SiteProvisioningExceptionType.SiteNamingConflict })
		{
			result = Microsoft.Office.Server.UserProfiles.SiteSyncProvisioningState.NamingConflict;
		}
		return result;
	}
}
