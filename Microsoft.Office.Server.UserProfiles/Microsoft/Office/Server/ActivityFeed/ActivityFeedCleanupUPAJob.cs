using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ActivityFeed;

[Guid("71AB7260-1AA7-42d4-89CC-DCF4E639AFBD")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal class ActivityFeedCleanupUPAJob : Microsoft.Office.Server.Administration.UserProfileApplicationJob
{
	internal const string ActivityFeedCleanupJobName = "ActivityFeedCleanupJob";

	public override string JobDisplayName => StringResourceManager.GetString("ActivityFeedCleanupJobTitle");

	public override string JobDescription => StringResourceManager.GetString("ActivityFeedCleanupJobDescription");

	public override SPSchedule DefaultSchedule => Microsoft.Office.Server.UserProfiles.ScheduledJobHelper.GetScheduleDaily(3);

	public ActivityFeedCleanupUPAJob()
	{
	}

	internal ActivityFeedCleanupUPAJob(Microsoft.Office.Server.Administration.UserProfileApplication application)
		: base(application, "ActivityFeedCleanupJob")
	{
	}

	public override void Execute()
	{
		Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = base.UserProfileApplication;
		foreach (Guid partitionID in userProfileApplication.PartitionIDs)
		{
			try
			{
				ActivityFeedGatherer activityFeedGatherer = new ActivityFeedGatherer(userProfileApplication, partitionID);
				activityFeedGatherer.ExecuteActivityFeedCleanupJob();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1701525365u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception while executing ActivityFeedCleanupJob cleanup, in partition " + partitionID.ToString() + ". Will retry on next run: {0}", ex);
			}
		}
	}
}
