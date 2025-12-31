using System;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.Audience;

[Guid("71AB7260-1AA7-42d4-89CC-DCF4E639AFBF")]
internal class AudienceCompilationJob : Microsoft.Office.Server.Administration.UserProfileApplicationJob
{
	public override string JobDisplayName => StringResourceManager.GetString("UserProfileApplication_AudienceCompilationJobName");

	public override string JobDescription => StringResourceManager.GetString("UserProfileApplication_AudienceCompilationJobDescription");

	public override SPSchedule DefaultSchedule => Microsoft.Office.Server.UserProfiles.ScheduledJobHelper.GetScheduleWeekly(DayOfWeek.Saturday, 1);

	public AudienceCompilationJob()
	{
	}

	internal AudienceCompilationJob(Microsoft.Office.Server.Administration.UserProfileApplication application)
		: base(application, "AudienceCompilationJob")
	{
	}

	public override void Execute()
	{
		Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = base.UserProfileApplication;
		EnsureAudienceRulesUpgraded(userProfileApplication);
		foreach (Guid partitionID in userProfileApplication.PartitionIDs)
		{
			string[] array = (string[])Array.CreateInstance(typeof(string), 5);
			array[0] = userProfileApplication.Id.ToString();
			array[1] = "1";
			array[2] = "1";
			array[3] = null;
			array[4] = partitionID.ToString();
			AudienceJob.RunAudienceJob(array);
		}
	}

	private static void EnsureAudienceRulesUpgraded(Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication)
	{
		if (!userProfileApplication.ProfileDatabase.AudienceRulesNeedUpgrade)
		{
			return;
		}
		ULS.SendTraceTag(1718629221u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "AudienceCompilationJob: Starting upgrade of AudienceRules for UserProfileApplication '{0}'", userProfileApplication.Name);
		try
		{
			foreach (Guid partitionID in userProfileApplication.PartitionIDs)
			{
				AudienceManager audienceManager = new AudienceManager(userProfileApplication, partitionID);
				audienceManager.AccountNameLookupDisabled = true;
				foreach (Audience audience in audienceManager.Audiences)
				{
					try
					{
						ULS.SendTraceTag(1718629222u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "AudienceCompilationJob: Starting upgrade of AudienceRule '{0}' for UserProfileApplication '{1}'", audience.AudienceName, userProfileApplication.Name);
						audience.AudienceRules = audience.AudienceRules;
						audience.Commit();
						ULS.SendTraceTag(1718629223u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "AudienceCompilationJob: Finished upgrade of AudienceRule '{0}' for UserProfileApplication '{1}'", audience.AudienceName, userProfileApplication.Name);
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(1735356467u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "AudienceCompilationJob: Encountered error upgrading AudienceRule '{0}' for UserProfileApplication '{1}': {2}", audience.AudienceName, userProfileApplication.Name, ex);
					}
				}
			}
			userProfileApplication.ProfileDatabase.AudienceRulesNeedUpgrade = false;
			userProfileApplication.ProfileDatabase.Update();
			ULS.SendTraceTag(1718629224u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "AudienceCompilationJob: Finished upgrade of AudienceRules for UserProfileApplication '{0}'", userProfileApplication.Name);
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(1718629225u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "AudienceCompilationJob: Encountered error upgrading AudienceRules for UserProfileApplication '{0}': {1}", userProfileApplication.Name, ex2);
		}
	}
}
