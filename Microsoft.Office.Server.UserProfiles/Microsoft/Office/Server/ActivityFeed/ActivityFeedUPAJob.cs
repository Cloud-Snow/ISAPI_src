using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ActivityFeed;

[Guid("71AB7260-1AA7-42d4-89CC-DCF4E639AFBE")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
internal class ActivityFeedUPAJob : Microsoft.Office.Server.Administration.UserProfileApplicationJob
{
	internal const string ActivityFeedJobName = "ActivityFeedJob";

	public override string JobDisplayName => StringResourceManager.GetString("ActivityFeedJobTitle");

	public override string JobDescription => StringResourceManager.GetString("ActivityFeedJobDescription");

	public override SPSchedule DefaultSchedule
	{
		get
		{
			SPMinuteSchedule sPMinuteSchedule = new SPMinuteSchedule();
			sPMinuteSchedule.Interval = 10;
			return sPMinuteSchedule;
		}
	}

	public ActivityFeedUPAJob()
	{
	}

	internal ActivityFeedUPAJob(Microsoft.Office.Server.Administration.UserProfileApplication application)
		: base(application, "ActivityFeedJob")
	{
	}

	public override void Execute()
	{
		Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = base.UserProfileApplication;
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(userProfileApplication);
		foreach (Guid partitionID in userProfileApplication.PartitionIDs)
		{
			if ((!(partitionID == SPSiteSubscriptionIdentifier.Default.Id) || SPServiceApplicationProxyUtilities.GetPartitionOptions(proxy) == SPPartitionOptions.UnPartitioned) && proxy.GetNewsFeedEnabled(partitionID))
			{
				try
				{
					ActivityManager am = new ActivityManager(proxy, partitionID);
					ActivityFeedGatherer activityFeedGatherer = new ActivityFeedGatherer(am);
					activityFeedGatherer.ExecuteActivityFeedJob();
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1701525363u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Exception while executing ActivityFeedJob, in partition " + partitionID.ToString() + ". Will retry on next run: {0}", ex);
				}
			}
		}
	}
}
