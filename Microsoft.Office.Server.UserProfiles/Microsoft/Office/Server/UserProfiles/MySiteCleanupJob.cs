using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

[Guid("752FC8C4-4EA8-4781-8B75-995563AAD5ED")]
internal class MySiteCleanupJob : SPFirstAvailableServiceJobDefinition
{
	private enum NotificationStatus
	{
		FirstEmailSent = 1,
		ReminderEmailSent
	}

	private delegate void ProcessMySiteDelegate(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, Guid siteID, string name, string managerEmail);

	private sealed class ProfileScheduledForRemoval
	{
		public enum ScheduleState : byte
		{
			Restored,
			Marked,
			Scheduled,
			Rescheduling
		}

		public long RecordID { get; private set; }

		public Guid UserID { get; private set; }

		public ScheduleState State { get; private set; }

		public ProfileScheduledForRemoval(long recordID, Guid userID, ScheduleState state)
		{
			RecordID = recordID;
			UserID = userID;
			State = state;
		}
	}

	internal const int NumberOfDaysBeforeDeletion = 14;

	internal const int NumberOfDaysBeforeReminder = 11;

	internal const int NumberOfDaysBeforeProfileRemoval = 30;

	internal const int NumberOfDaysBeforeMySiteDeletion = 30;

	internal const int NumberOfDaysBeforeMySiteDeletionReminder = 27;

	[Persisted]
	private string handlerString;

	public override string Description => StringResourceManager.GetString("Job_MySiteCleanup_Desc");

	internal Type ProfileDeleteEventHandler
	{
		get
		{
			Type result = typeof(MySiteProfileHandler);
			if (!string.IsNullOrEmpty(handlerString))
			{
				try
				{
					result = Type.GetType(handlerString, throwOnError: true, ignoreCase: true);
				}
				catch (TypeLoadException ex)
				{
					ULS.SendExceptionTag(1869047910u, ULSCat.msoulscat_SPS_UserProfiles, ex, "Failure loading custom ProfileDeleteEventHandler: {0}", ex.ToString());
				}
			}
			return result;
		}
		set
		{
			if (IsIProfileEventInterface(value))
			{
				handlerString = value.AssemblyQualifiedName;
				return;
			}
			throw new TypeLoadException(StringResourceManager.GetString("MySiteCleanupJob_MustImplement"));
		}
	}

	public static string DefaultJobName => "mysitecleanup";

	public override string DisplayName => StringResourceManager.GetString("MySiteCleanupJobTitle");

	public MySiteCleanupJob()
	{
	}

	public MySiteCleanupJob(SPService service)
		: this(DefaultJobName, service)
	{
	}

	public MySiteCleanupJob(string strName, SPService service)
		: base(strName, service)
	{
	}

	private static string[] GetPendingDeletions(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		List<string> list = new List<string>();
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = userProfileApplicationProxy.GetProfileDatabaseSqlSession(partitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "Profile_GetDeletedUserList");
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			try
			{
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				while (sqlDataReader.Read())
				{
					if (!Convert.IsDBNull(sqlDataReader["NTName"]))
					{
						list.Add((string)sqlDataReader["NTName"]);
					}
				}
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1869047911u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MySiteCleanup::GetPendingDeletions(): PartitionID '{0}', Exception '{1}'.", partitionID.ToString(), ex);
			}
		}
		return list.ToArray();
	}

	internal static bool IsIProfileEventInterface(Type handlerType)
	{
		return null != handlerType.GetInterface(typeof(IProfileEventInterface).FullName);
	}

	private void ProcessPendingProfileDeletion(string username, UserProfileManager upm)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("MySiteCleanup - Delete User Profile", TaggingUtilities.ReserveTag(6133535u), TaggingUtilities.ReserveTag(6133536u), TaggingUtilities.ReserveTag(6133537u), SPLogType.Diagnostic);
		Dictionary<string, object> dictionary = null;
		try
		{
			UserProfile userProfile = upm.GetUserProfile(username, doNotResolveToMasterAccount: true);
			Exception ex;
			string text = SPUtility.TryGetStringFromBinaryUserId(userProfile.BinaryID, out ex);
			dictionary = new Dictionary<string, object>();
			dictionary.Add("username", username);
			dictionary.Add("partitionID", upm.PartitionID.ToString());
			if (ex != null)
			{
				text = "UNKNOWN";
				ULS.SendTraceTag(6045913u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MySiteCleanup.ProcessPendingProfileDeletion: Unable to retrieve user's PUID: {0}", ex);
			}
			Type profileDeleteEventHandler = ProfileDeleteEventHandler;
			if (IsIProfileEventInterface(profileDeleteEventHandler))
			{
				IProfileEventInterface profileEventInterface = (IProfileEventInterface)Activator.CreateInstance(profileDeleteEventHandler);
				bool flag = false;
				if (profileEventInterface != null)
				{
					ULS.SendTraceTag(6045914u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "MySiteCleanup.ProcessPendingProfileDeletion: About to run pre-removal tasks for user profile(PartitionID '{0}', ID '{1}', AccountName '{2}', PUID '{3}').", upm.PartitionID, userProfile.ID, username, text);
					flag = profileEventInterface.PreProfileDeleted(userProfile);
					ULS.SendTraceTag(6045915u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "MySiteCleanup.ProcessPendingProfileDeletion: User profile pre-removal tasks completed: {0}.", flag);
				}
				else
				{
					ULS.SendTraceTag(6045916u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MySiteCleanup.ProcessPendingProfileDeletion: could not create an instance of type '{0}' that should implement interface 'IProfileEventInterface'.", profileDeleteEventHandler);
				}
				if (flag)
				{
					ULS.SendTraceTag(6045917u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "MySiteCleanup.ProcessPendingProfileDeletion: About to remove user profile(PartitionID '{0}', ID '{1}', AccountName '{2}', PUID '{3}').", upm.PartitionID, userProfile.ID, username, text);
					upm.RemoveUserProfile(userProfile.ID);
					ULS.SendTraceTag(6045918u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "MySiteCleanup.ProcessPendingProfileDeletion: Removed user profile(PartitionID '{0}', ID '{1}', AccountName '{2}', PUID '{3}').", upm.PartitionID, userProfile.ID, username, text);
					sPReliabilityMonitor.Success(dictionary);
				}
				else
				{
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6133538u), "Could not run pre-removal tasks for the user", dictionary);
				}
			}
		}
		catch (Exception ex2)
		{
			if (ex2 is UserProfileException ex3 && ex3.ProfileError == Microsoft.Office.Server.UserProfiles.UserProfileError.DatabaseReadOnly)
			{
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6631435u), "UPA database is in RO mode.", dictionary);
				throw;
			}
			ULS.SendTraceTag(1869047924u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MySiteCleanup: Unable to delete user profile ({0}), PartitionID '{1}'.  Exception: '{2}'", username, upm.PartitionID.ToString(), ex2.ToString());
			sPReliabilityMonitor.UnexpectedFailure(ex2, dictionary);
		}
	}

	private static bool ShouldUpdatePortalUrl(SPSite site, Guid partitionID, Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy)
	{
		string portalUrl = site.PortalUrl;
		string previousMySitePortalUrl = userProfileApplicationProxy.GetPreviousMySitePortalUrl(partitionID);
		if (string.IsNullOrEmpty(previousMySitePortalUrl) || string.IsNullOrEmpty(portalUrl))
		{
			return false;
		}
		if (previousMySitePortalUrl.Equals(portalUrl, StringComparison.OrdinalIgnoreCase))
		{
			return false;
		}
		return true;
	}

	private static void UpdatePortalSiteUrl(SPSite site, Guid partitionID, Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy)
	{
		if (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.MySiteCleanupUpdatePortalSiteUrl, partitionID))
		{
			ULS.SendTraceTag(6146072u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "MySiteCleanup: UpdatePortalSiteUrl will not continue due to a flight being turned on. PartitionID '{0}'.", partitionID.ToString());
			return;
		}
		bool flag = true;
		string portalUrl = site.PortalUrl;
		string portalName = site.PortalName;
		SPBaseCollection sPBaseCollection = null;
		sPBaseCollection = ((site.SiteSubscription == null) ? ((SPBaseCollection)site.WebApplication.Sites) : ((SPBaseCollection)site.SiteSubscription.Sites));
		if (sPBaseCollection == null)
		{
			return;
		}
		foreach (SPSite item in sPBaseCollection)
		{
			using (item)
			{
				try
				{
					if (!item.RootWeb.WebTemplate.Equals("SPSPERS", StringComparison.OrdinalIgnoreCase))
					{
						continue;
					}
					SPServiceContext context = SPServiceContext.GetContext(item);
					Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(context);
					if (!(rawPartitionID != partitionID))
					{
						if (!string.Equals(item.PortalUrl, portalUrl, StringComparison.Ordinal))
						{
							item.PortalUrl = portalUrl;
						}
						if (!string.Equals(item.PortalName, portalName, StringComparison.Ordinal))
						{
							item.PortalName = portalName;
						}
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1869047925u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MySiteCleanup: Unable to update portal url for web application '{0}', PartitionID '{1}', portal site URL '{2}'.  Exception: '{3}'", site.WebApplication.Id.ToString(), partitionID.ToString(), portalUrl, ex.ToString());
					flag = false;
				}
			}
		}
		if (flag)
		{
			userProfileApplicationProxy.SetPreviousMySitePortalUrl(site.PortalUrl, partitionID);
		}
	}

	private static void UpdatePortalSiteUrlIfNeeded(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, string mySiteUrl)
	{
		try
		{
			mySiteUrl = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureNoTrailingSlash(mySiteUrl);
			using SPSite site = new SPSite(mySiteUrl);
			ULS.SendTraceTag(1869047927u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "MySiteCleanup: Checking PartitionID '{0}', portal site URL '{1}'", partitionID, mySiteUrl);
			try
			{
				if (ShouldUpdatePortalUrl(site, partitionID, userProfileApplicationProxy))
				{
					ULS.SendTraceTag(1869047928u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "MySiteCleanup: Updating PartitionID '{0}', portal site URL '{1}'", partitionID, mySiteUrl);
					UpdatePortalSiteUrl(site, partitionID, userProfileApplicationProxy);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(963195249u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MySiteCleanup: Failed to update PartitionID '{0}', Portal Site URL '{1}' on personal sites, skipping this portion of the job. Exception: {2}", partitionID, mySiteUrl, ex);
			}
			ULS.SendTraceTag(1869047929u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "MySiteCleanup: Finished checking PartitionID '{0}', portal site URL '{1}'", partitionID, mySiteUrl);
		}
		catch (FileNotFoundException)
		{
			ULS.SendTraceTag(1869048162u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "MySiteCleanup: FileNotFoundException while cleaning up mysites for user profile application {0}, PartitionID '{1}', portal site url '{2}'. This is expected if this WFE doesn't have access to the MySite host", userProfileApplicationProxy.AppID, partitionID, mySiteUrl);
		}
	}

	private void CleanupProfiles(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("MySiteCleanup - CleanupProfiles", TaggingUtilities.ReserveTag(6133539u), TaggingUtilities.ReserveTag(6133568u), TaggingUtilities.ReserveTag(6133569u), SPLogType.Diagnostic);
		bool flag = true;
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("partitionID", partitionID.ToString());
		string text = userProfileApplicationProxy.GetMySitePortalUrl(ServerApplication.CurrentUrlZone, partitionID);
		if (!Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.UserProfileUPNRenaming, partitionID))
		{
			if (!string.IsNullOrEmpty(text))
			{
				try
				{
					dictionary.Add("mysiteUrl", text);
					text = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureNoTrailingSlash(text);
					using SPSite site = new SPSite(text);
					ULS.SendTraceTag(6045919u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "MySiteCleanup: Checking PartitionID '{0}', portal site URL '{1}'", partitionID.ToString(), text);
					try
					{
						if (ShouldUpdatePortalUrl(site, partitionID, userProfileApplicationProxy))
						{
							ULS.SendTraceTag(6045920u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "MySiteCleanup: Updating PartitionID '{0}', portal site URL '{1}'", partitionID.ToString(), text);
							UpdatePortalSiteUrl(site, partitionID, userProfileApplicationProxy);
						}
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(6045921u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MySiteCleanup: Failed to update PartitionID '{0}', Portal Site URL '{1}' on personal sites, skipping this portion of the job. Exception: {2}", partitionID.ToString(), text, ex);
					}
					ULS.SendTraceTag(6045922u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "MySiteCleanup: Finished checking PartitionID '{0}', portal site URL '{1}'", partitionID.ToString(), text);
					DeleteUserProfiles(userProfileApplicationProxy, partitionID);
				}
				catch (FileNotFoundException)
				{
					flag = false;
					ULS.SendTraceTag(6045923u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "MySiteCleanup: FileNotFoundException while cleaning up mysites for user profile application {0}, PartitionID '{1}', portal site url '{2}'. This is expected if this WFE doesn't have access to the MySite host", userProfileApplicationProxy.AppID.ToString(), partitionID.ToString(), text);
					sPReliabilityMonitor.UnexpectedFailure("MySiteCleanup: FileNotFoundException while cleaning up mysites. This is expected if this WFE does not have access to the MySite host.", dictionary);
				}
				catch (Exception ex3)
				{
					flag = false;
					ULS.SendTraceTag(1869048186u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MySiteCleanup: Unable to run cleanup job for user profile application {0}, PartitionID '{1}', portal site url '{2}'.  Exception: {3}", userProfileApplicationProxy.AppID.ToString(), partitionID.ToString(), text, ex3.ToString());
					sPReliabilityMonitor.UnexpectedFailure(ex3, dictionary);
				}
			}
			else
			{
				DeleteUserProfiles(userProfileApplicationProxy, partitionID);
			}
		}
		else
		{
			try
			{
				if (!string.IsNullOrEmpty(text))
				{
					dictionary.Add("mysiteUrl", text);
					UpdatePortalSiteUrlIfNeeded(userProfileApplicationProxy, partitionID, text);
				}
				UserProfileManager upm = new UserProfileManager(userProfileApplicationProxy, partitionID);
				ScheduleDeletedUserProfilesForRemoval(upm);
				IEnumerable<ProfileScheduledForRemoval> profilesScheduledForRemoval = GetProfilesScheduledForRemoval(upm);
				foreach (ProfileScheduledForRemoval item in profilesScheduledForRemoval)
				{
					switch (item.State)
					{
					case ProfileScheduledForRemoval.ScheduleState.Restored:
						UnscheduleRestoredProfile(upm, item);
						continue;
					case ProfileScheduledForRemoval.ScheduleState.Scheduled:
						RemoveExpiredProfile(upm, item);
						continue;
					}
					ULS.SendTraceTag(6045952u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MySiteCleanup: Skipping profile (PartitionID '{0}', ProfileID '{1}', RecordID '{2}') removal because schedule is in an unexpected state '{3}'.", partitionID, item.UserID, item.RecordID, item.State);
				}
			}
			catch (Exception ex4)
			{
				flag = false;
				ULS.SendTraceTag(6045953u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MySiteCleanup: Unable to run cleanup job for user profile application '{0}', PartitionID '{1}', portal site url '{2}'.  Exception: {3}", userProfileApplicationProxy.AppID, partitionID, text, ex4);
				sPReliabilityMonitor.UnexpectedFailure(ex4, dictionary);
			}
		}
		if (flag)
		{
			sPReliabilityMonitor.Success(dictionary);
		}
	}

	private void DeleteUserProfiles(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		try
		{
			string[] pendingDeletions = GetPendingDeletions(userProfileApplicationProxy, partitionID);
			UserProfileManager upm = new UserProfileManager(userProfileApplicationProxy, partitionID);
			string[] array = pendingDeletions;
			foreach (string username in array)
			{
				ProcessPendingProfileDeletion(username, upm);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(963195250u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MySiteCleanup: Failed to process deleted UserProfile objects for tenant PartitionID '{0}', skipping this portion of the job. Exception: {1}", partitionID.ToString(), ex);
			if (ex is UserProfileException ex2 && ex2.ProfileError == Microsoft.Office.Server.UserProfiles.UserProfileError.DatabaseReadOnly)
			{
				throw;
			}
		}
	}

	private static void RemoveExpiredProfile(UserProfileManager upm, ProfileScheduledForRemoval profile)
	{
		Guid partitionID = upm.PartitionID;
		Guid userID = profile.UserID;
		try
		{
			upm.RemoveUserProfile(userID);
		}
		catch (Exception ex)
		{
			if (ex is UserProfileException ex2 && ex2.ProfileError == Microsoft.Office.Server.UserProfiles.UserProfileError.DatabaseReadOnly)
			{
				ULS.SendTraceTag(6631436u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "UserProfileCleanupJob::Expected Failure - UPA in ReadOnly Mode. PartitionID '{0}', UserID '{1}'.", partitionID, userID);
				throw;
			}
			ULS.SendTraceTag(6045954u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "UserProfileCleanupJob::RemoveExpiredProfile(PartitionID '{0}', UserID '{1}'): Exception {2}.", partitionID, userID, ex);
		}
	}

	private static void UnscheduleRestoredProfile(UserProfileManager upm, ProfileScheduledForRemoval removalInfo)
	{
		Guid userID = removalInfo.UserID;
		long recordID = removalInfo.RecordID;
		Guid partitionID = upm.PartitionID;
		UserProfile userProfile = upm.GetUserProfile(userID, loadFullProfile: true);
		string text = userProfile.GetUnmangledAccountName() ?? userProfile.AccountName;
		Exception ex;
		string text2 = SPUtility.TryGetStringFromBinaryUserId(userProfile.BinaryID, out ex);
		if (ex != null)
		{
			text2 = "UNKNOWN";
			ULS.SendTraceTag(6045955u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MySiteCleanup::UnscheduleRestoredProfile: Unable to retrieve user's PUID: {0}", ex);
		}
		try
		{
			ULS.SendTraceTag(6045956u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "MySiteCleanup::UnscheduleRestoredProfile: About to un-schedule user profile(PartitionID '{0}', ID '{1}', AccountName '{2}', PUID '{3}')'s MySite from removal.", partitionID, userID, text, text2);
			RemoveMySiteDeletionSchedule(userProfile, upm);
			ULS.SendTraceTag(6045957u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "MySiteCleanup::UnscheduleRestoredProfile: About to un-schedule user profile(PartitionID '{0}', ID '{1}', AccountName '{2}', PUID '{3}') from removal.", partitionID, userID, text, text2);
			RemoveProfileRemovalSchedule(recordID, userID, upm);
			ULS.SendTraceTag(6045958u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "MySiteCleanup::UnscheduleRestoredProfile: Un-scheduled user profile(PartitionID '{0}', ID '{1}', AccountName '{2}', PUID '{3}') from removal.", partitionID, userID, text, text2);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(6045959u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MySiteCleanup::UnscheduleRestoredProfile(PartitionID '{0}', ID '{1}', AccountName '{2}', PUID '{3}'): Failed to schedule profile for deletion. Exception {4}", partitionID, userID, recordID, text2, ex2);
		}
	}

	private void ScheduleDeletedUserProfilesForRemoval(UserProfileManager upm)
	{
		Guid partitionID = upm.PartitionID;
		try
		{
			IEnumerable<ProfileScheduledForRemoval> userProfilesMarkedForDeletion = GetUserProfilesMarkedForDeletion(upm);
			foreach (ProfileScheduledForRemoval item in userProfilesMarkedForDeletion)
			{
				Guid userID = item.UserID;
				long recordID = item.RecordID;
				ULS.SendTraceTag(8201426u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "MySiteCleanup::ScheduleDeletedUserProfilesForRemoval(PartitionID '{0}'): Attempting to schedule profile recordId {1} for deletion", partitionID, recordID);
				try
				{
					UserProfile userProfile = upm.GetUserProfile(userID, loadFullProfile: true);
					if (item.State == ProfileScheduledForRemoval.ScheduleState.Rescheduling)
					{
						RemoveMySiteDeletionSchedule(userProfile, upm);
						ULS.SendTraceTag(8201427u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "MySiteCleanup::ScheduleDeletedUserProfilesForRemoval(PartitionID '{0}'): Removed MySite Deletion Schedule for profile recordId '{1}'. Deletion is being rescheduled.", partitionID, recordID);
					}
					if (RaisePreProfileDeletionEvent(userProfile, upm))
					{
						ScheduleProfileForRemoval(recordID, userProfile, upm);
						continue;
					}
					ULS.SendTraceTag(6045960u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MySiteCleanup::ScheduleDeletedUserProfilesForRemoval(PartitionID '{0}'): RaisePreProfileDeletionEvent returned false, so not scheduling profile '{1}' for removal.", partitionID, userID);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(6045961u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MySiteCleanup::ScheduleDeletedUserProfilesForRemoval(PartitionID '{0}'): Exception while trying to schedule profile '{1}' for deletion: {2}", partitionID, userID, ex);
				}
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(6045962u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MySiteCleanup::ScheduleDeletedUserProfilesForRemoval(PartitionID: '{0}'): Exception: {1}", partitionID, ex2);
		}
	}

	private static IEnumerable<ProfileScheduledForRemoval> GetProfilesScheduledForRemoval(UserProfileManager upm)
	{
		Guid partitionID = upm.PartitionID;
		List<ProfileScheduledForRemoval> list = new List<ProfileScheduledForRemoval>();
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = upm.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(partitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_GetProfilesScheduledForRemoval");
			sqlCommand.Parameters.Add("@CorrelationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@PartitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
			sqlCommand.Parameters.Add("@DaysSinceScheduled", SqlDbType.Int).Value = 30;
			try
			{
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				int ordinal = sqlDataReader.GetOrdinal("RecordID");
				int ordinal2 = sqlDataReader.GetOrdinal("ProfileID");
				int ordinal3 = sqlDataReader.GetOrdinal("ScheduleState");
				while (sqlDataReader.Read())
				{
					try
					{
						long @int = sqlDataReader.GetInt64(ordinal);
						Guid guid = sqlDataReader.GetGuid(ordinal2);
						ProfileScheduledForRemoval.ScheduleState state = (ProfileScheduledForRemoval.ScheduleState)sqlDataReader.GetByte(ordinal3);
						list.Add(new ProfileScheduledForRemoval(@int, guid, state));
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(6045963u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "UserProfileCleanupJob::GetProfilesScheduledForRemoval(PartitionID '{0}'): Exception {1}.", partitionID, ex);
					}
				}
			}
			catch (SqlException ex2)
			{
				ULS.SendTraceTag(6045964u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "UserProfileCleanupJob::GetProfilesScheduledForRemoval(PartitionID '{0}'): Exception '{1}'.", partitionID, ex2);
			}
		}
		return list;
	}

	private static IEnumerable<ProfileScheduledForRemoval> GetUserProfilesMarkedForDeletion(UserProfileManager upm)
	{
		List<ProfileScheduledForRemoval> list = new List<ProfileScheduledForRemoval>();
		Guid partitionID = upm.PartitionID;
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = upm.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(partitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_GetProfilesMarkedForDeletion");
			sqlCommand.Parameters.Add("@CorrelationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@PartitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
			try
			{
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				int ordinal = sqlDataReader.GetOrdinal("RecordID");
				int ordinal2 = sqlDataReader.GetOrdinal("ProfileID");
				int ordinal3 = sqlDataReader.GetOrdinal("ScheduleState");
				while (sqlDataReader.Read())
				{
					try
					{
						long @int = sqlDataReader.GetInt64(ordinal);
						Guid guid = sqlDataReader.GetGuid(ordinal2);
						ProfileScheduledForRemoval.ScheduleState state = (ProfileScheduledForRemoval.ScheduleState)sqlDataReader.GetByte(ordinal3);
						ProfileScheduledForRemoval item = new ProfileScheduledForRemoval(@int, guid, state);
						list.Add(item);
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(6045965u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MySiteCleanup::GetUserProfilesMarkedForDeletion(PartitionID '{0}'): Failed to read a row. Exception '{1}'.", partitionID, ex);
					}
				}
			}
			catch (SqlException ex2)
			{
				ULS.SendTraceTag(6045966u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MySiteCleanup::GetUserProfilesMarkedForDeletion(PartitionID '{0}'): Exception '{1}'.", partitionID, ex2);
			}
		}
		ULS.SendTraceTag(8201428u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "MySiteCleanup::GetUserProfilesMarkedForDeletion(PartitionID '{0}'): Found '{1}' profile(s) marked for deletion", partitionID, list.Count);
		return list;
	}

	private bool RaisePreProfileDeletionEvent(UserProfile profile, UserProfileManager upm)
	{
		try
		{
			IProfileEventInterface profileEventInterface = CreateProfileEventHandler();
			if (profileEventInterface == null)
			{
				ULS.SendTraceTag(6045967u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "MySiteCleanup::RaisePreProfileDeletionEvent(UserID '{0}', PartitionID '{1}'): No Profile Event Handler created, so cannot call PreProfileDeleted.", profile.ID, upm.PartitionID);
				return false;
			}
			return profileEventInterface.PreProfileDeleted(profile);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6045968u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MySiteCleanup::RaisePreProfileDeletionEvent(UserID '{0}', PartitionID '{1}'): Unable to delete user profile. Exception: '{2}'", profile.ID, upm.PartitionID, ex);
			throw;
		}
	}

	private static void ScheduleProfileForRemoval(long recordId, UserProfile profile, UserProfileManager upm)
	{
		string text = profile.GetUnmangledAccountName() ?? profile.AccountName;
		Exception ex;
		string text2 = SPUtility.TryGetStringFromBinaryUserId(profile.BinaryID, out ex);
		if (ex != null)
		{
			text2 = "UNKNOWN";
			ULS.SendTraceTag(6045969u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MySiteCleanup::ScheduleProfileForRemoval: Unable to retrieve user's PUID: {0}", ex);
		}
		Guid partitionID = upm.PartitionID;
		Guid iD = profile.ID;
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = upm.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(partitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_ScheduleProfileForRemoval");
		sqlCommand.Parameters.Add("@CorrelationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@PartitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
		sqlCommand.Parameters.Add("@RecordID", SqlDbType.BigInt).Value = recordId;
		sqlCommand.Parameters.Add("@ProfileID", SqlDbType.UniqueIdentifier).Value = iD;
		try
		{
			ULS.SendTraceTag(6045970u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "MySiteCleanup::ScheduleProfileForRemoval: About to schedule user profile(PartitionID '{0}', ID '{1}', AccountName '{2}', PUID '{3}') for removal.", partitionID, iD, text, text2);
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			ULS.SendTraceTag(6045971u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "MySiteCleanup::ScheduleProfileForRemoval: Scheduled user profile(PartitionID '{0}', ID '{1}', AccountName '{2}', PUID '{3}') for removal.", partitionID, iD, text, text2);
		}
		catch (SqlException ex2)
		{
			ULS.SendTraceTag(6045972u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MySiteCleanup::ScheduleProfileForRemoval(PartitionID '{0}', ID '{1}', AccountName '{2}', PUID '{3}'): Exception '{4}'", partitionID, iD, text, text2, ex2);
		}
	}

	private static void RemoveProfileRemovalSchedule(long recordId, Guid profileId, UserProfileManager upm)
	{
		Guid partitionID = upm.PartitionID;
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = upm.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(partitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_RemoveProfileFromRemovalSchedule");
		sqlCommand.Parameters.Add("@CorrelationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@PartitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
		sqlCommand.Parameters.Add("@RecordID", SqlDbType.BigInt).Value = recordId;
		sqlCommand.Parameters.Add("@ProfileID", SqlDbType.UniqueIdentifier).Value = profileId;
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(6045973u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "MySiteCleanup::RemoveProfileRemovalSchedule(PartitionID '{0}', RecordID '{1}', ProfileID '{2}'): Exception '{3}'", partitionID, recordId, profileId, ex);
		}
	}

	private IProfileEventInterface CreateProfileEventHandler()
	{
		Type profileDeleteEventHandler = ProfileDeleteEventHandler;
		if (!IsIProfileEventInterface(profileDeleteEventHandler))
		{
			return null;
		}
		return (IProfileEventInterface)Activator.CreateInstance(profileDeleteEventHandler);
	}

	private static void SendReminderEmail(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, Guid siteID, string name, string managerEmail)
	{
		bool flag = true;
		using (SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("MySiteCleanup - SendReminderEmail", TaggingUtilities.ReserveTag(6133570u), TaggingUtilities.ReserveTag(6133571u), TaggingUtilities.ReserveTag(6133572u), SPLogType.Diagnostic))
		{
			Dictionary<string, object> dictionary = new Dictionary<string, object>();
			dictionary.Add("siteID", siteID.ToString());
			dictionary.Add("partitionID", partitionID.ToString());
			if (userProfileApplicationProxy.GetAccessDelegationOnMySiteCleanupEnabled(partitionID))
			{
				try
				{
					if (!string.IsNullOrEmpty(managerEmail))
					{
						using SPSite sPSite = new SPSite(siteID);
						string format = StringResourceManager.GetString("ProfileDelete_MessageSubject");
						string format2 = StringResourceManager.GetString("ProfileDelete_MessageBody");
						format = string.Format(CultureInfo.CurrentCulture, format, new object[1] { name });
						bool flag2 = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.UserProfileUPNRenaming, partitionID);
						format2 = string.Format(CultureInfo.CurrentCulture, format2, new object[3]
						{
							name,
							(!flag2) ? 3 : 3,
							sPSite.Url
						});
						MySiteProfileHandler.SendMail(sPSite.RootWeb, managerEmail, format, format2);
						sPReliabilityMonitor.Success(dictionary);
					}
				}
				catch (FileNotFoundException)
				{
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6133573u), "Site Not Found", dictionary);
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(1701339957u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MySiteCleanup::SendReminderEmail(): PartitionID '{0}', SiteID '{1}', Exception '{2}'.", partitionID, siteID, ex2);
					sPReliabilityMonitor.UnexpectedFailure(ex2, dictionary);
					flag = false;
				}
			}
			else
			{
				ULS.SendTraceTag(1954177u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "MySiteCleanup: Reminder email for scheduled deletion will NOT be sent to Manager or Secondary MySite Owner (even if they exist) since AccessDelegationOnMySiteCleanup is not enabled by the farm or tenant administrator.");
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6133574u), "AccessDelegationOnMySiteCleanup is not enabled by the farm or tenant administrator", dictionary);
			}
		}
		if (flag)
		{
			UpdateMySiteDeletionSchedule(userProfileApplicationProxy, partitionID, siteID, NotificationStatus.ReminderEmailSent);
		}
	}

	private static void DeleteMySite(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, Guid siteID, string name, string managerEmail)
	{
		bool flag = false;
		Dictionary<string, object> dictionary = null;
		using (SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("MySiteCleanup - Delete MySite", TaggingUtilities.ReserveTag(6133575u), TaggingUtilities.ReserveTag(6133576u), TaggingUtilities.ReserveTag(6133577u), SPLogType.Diagnostic))
		{
			try
			{
				dictionary = new Dictionary<string, object>();
				dictionary.Add("siteID", siteID.ToString());
				dictionary.Add("partitionID", partitionID.ToString());
				using SPSite sPSite = new SPSite(siteID);
				if (!sPSite.ContentDatabase.IsReadOnly)
				{
					string url = sPSite.Url;
					sPSite.Delete(deleteADAccounts: false, gradualDelete: true);
					flag = true;
					ULS.SendTraceTag(1954178u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MySiteCleanup: Site has been successfully deleted: '{0}'.", url);
					sPReliabilityMonitor.Success(dictionary);
				}
				else
				{
					sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6420293u), "Database is readonly", dictionary);
				}
			}
			catch (FileNotFoundException)
			{
				flag = true;
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6133578u), "Site Not Found", dictionary);
			}
			catch (Exception ex2)
			{
				ULS.SendTraceTag(1701339958u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MySiteCleanup::DeleteMySite(): PartitionID '{0}', SiteID '{1}', Exception '{2}'.", partitionID, siteID, ex2);
				sPReliabilityMonitor.UnexpectedFailure(ex2, dictionary);
			}
		}
		if (flag)
		{
			RemoveMySiteDeletionSchedule(userProfileApplicationProxy, partitionID, siteID);
		}
	}

	private static void ProcessMySiteDeletion(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, int daysBefore, NotificationStatus status, ProcessMySiteDelegate processMySite)
	{
		DateTime utcNow = DateTime.UtcNow;
		DateTime dateTime = utcNow - new TimeSpan(daysBefore, 0, 0, 0, 0);
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = userProfileApplicationProxy.GetProfileDatabaseSqlSession(partitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_QueryMySiteDeletionSchedule");
		sqlCommand.Parameters.Add("@PartitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
		sqlCommand.Parameters.Add("@Status", SqlDbType.TinyInt).Value = status;
		sqlCommand.Parameters.Add("@CreatedBefore", SqlDbType.DateTime).Value = dateTime;
		try
		{
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			while (sqlDataReader.Read())
			{
				Guid siteID = (Guid)sqlDataReader["SiteID"];
				string name = (string)sqlDataReader["DisplayName"];
				string managerEmail = (string)sqlDataReader["Email"];
				try
				{
					processMySite(userProfileApplicationProxy, partitionID, siteID, name, managerEmail);
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1701339959u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MySiteCleanup::ProcessMySiteDeletion(): PartitionID '{0}', Exception {1}.", partitionID, ex);
				}
			}
		}
		catch (SqlException ex2)
		{
			ULS.SendTraceTag(1701339960u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MySiteCleanup::ProcessMySiteDeletion(): PartitionID '{0}', Exception '{1}'.", partitionID, ex2);
		}
	}

	private static void RemoveMySiteDeletionSchedule(UserProfile profile, UserProfileManager upm)
	{
		using SPSite sPSite = profile.PersonalSite;
		if (sPSite != null)
		{
			RemoveMySiteDeletionSchedule(upm.UserProfileApplicationProxy, upm.PartitionID, sPSite.ID);
		}
	}

	private static void RemoveMySiteDeletionSchedule(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, Guid siteID)
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = userProfileApplicationProxy.GetProfileDatabaseSqlSession(partitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_RemoveMySiteDeletionSchedule");
		sqlCommand.Parameters.Add("@PartitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
		sqlCommand.Parameters.Add("@SiteID", SqlDbType.UniqueIdentifier).Value = siteID;
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1701339961u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MySiteCleanup::RemoveMySiteDeletionSchedule(): PartitionID '{0}', SiteID '{1}', Exception '{2}'.", partitionID, siteID, ex);
		}
	}

	private static void UpdateMySiteDeletionSchedule(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, Guid siteID, NotificationStatus newStatus)
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = userProfileApplicationProxy.GetProfileDatabaseSqlSession(partitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_UpdateMySiteDeletionSchedule");
		sqlCommand.Parameters.Add("@Return_Value", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@PartitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
		sqlCommand.Parameters.Add("@SiteID", SqlDbType.UniqueIdentifier).Value = siteID;
		sqlCommand.Parameters.Add("@Status", SqlDbType.TinyInt).Value = newStatus;
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1701340208u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MySiteCleanup::UpdateMySiteDeletionSchedule(): PartitionID '{0}', SiteID '{1}', Exception '{2}'.", partitionID, siteID, ex);
		}
	}

	private static void CleanupMySites(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		bool flag = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.UserProfileUPNRenaming, partitionID);
		int daysBefore = ((!flag) ? 14 : 30);
		ProcessMySiteDeletion(userProfileApplicationProxy, partitionID, daysBefore, NotificationStatus.ReminderEmailSent, DeleteMySite);
		int daysBefore2 = ((!flag) ? 11 : 27);
		ProcessMySiteDeletion(userProfileApplicationProxy, partitionID, daysBefore2, NotificationStatus.FirstEmailSent, SendReminderEmail);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void Execute(SPJobState jobState)
	{
		try
		{
			ULS.SendTraceTag(1869048417u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "MySiteCleanup: Execute");
			foreach (Microsoft.Office.Server.Administration.UserProfileApplicationProxy applicationProxy in Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy.ApplicationProxies)
			{
				foreach (Guid partitionID in applicationProxy.PartitionIDs)
				{
					try
					{
						SPSiteSubscription sPSiteSubscription = SPFarm.Local.SiteSubscriptions[partitionID];
						if (sPSiteSubscription == null)
						{
							ULS.SendTraceTag(8938197u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MySiteCleanupJob: Couldn't find SiteSubscription: [{0}]. Skipping this subscription. Farm ID: [{1}].", partitionID, SPFarm.Local.Id);
						}
						else
						{
							CleanupProfiles(applicationProxy, partitionID);
							CleanupMySites(applicationProxy, partitionID);
						}
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(8938198u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "MySiteCleanupJob: Exception processing partition ID: [{0}]. Skipping this subscription. Farm ID: [{1}]. Exception: {2}", partitionID, SPFarm.Local.Id, ex);
					}
				}
			}
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(845511023u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception while executing MySiteCleanupJob, will retry on next run: {0}", ex2);
		}
	}
}
