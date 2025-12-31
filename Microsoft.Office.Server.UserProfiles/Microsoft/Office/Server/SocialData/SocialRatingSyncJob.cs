using System;
using System.Data.SqlClient;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;
using Microsoft.SharePoint.Flighting.Runtime;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.SocialData;

[Guid("0988A4E4-01F9-46c5-BD15-46F1F20A74B8")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal class SocialRatingSyncJob : Microsoft.Office.Server.Administration.UserProfileApplicationProxyJob
{
	[Persisted]
	private int m_BatchSize = 1000;

	[Persisted]
	private int m_BatchCount = 10;

	public int BatchSize
	{
		get
		{
			return m_BatchSize;
		}
		set
		{
			m_BatchSize = value;
		}
	}

	public int BatchCount
	{
		get
		{
			return m_BatchCount;
		}
		set
		{
			m_BatchCount = value;
		}
	}

	public override string JobDisplayName => SPUtility.GetLocalizedString("$Resources:osrvcore,SocialRating_Sync_Job;", null, checked((uint)CultureInfo.CurrentUICulture.LCID));

	public override SPSchedule DefaultSchedule => Microsoft.Office.Server.UserProfiles.ScheduledJobHelper.GetScheduleHourly();

	public override string JobDescription => SPUtility.GetLocalizedString("$Resources:osrvcore,SocialRating_Sync_Job_Description;", null, checked((uint)CultureInfo.CurrentUICulture.LCID));

	public SocialRatingSyncJob()
	{
	}

	internal SocialRatingSyncJob(Microsoft.Office.Server.Administration.UserProfileApplicationProxy appProxy)
		: base(appProxy, "SocialRatingSyncJob")
	{
	}

	public override void Execute()
	{
		if (!VariantConfiguration.IsGlobalExpFeatureToggleEnabled(ExpFeatureId.DeprecateSocialRatings))
		{
			syncJobForDeprecatedSocialRating();
		}
	}

	private void syncJobForDeprecatedSocialRating()
	{
		try
		{
			ULS.SendTraceTag(964323695u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.High, "RatingSync: Analyzing rating data in UserProfileApplicationProxy '{0}'", base.UserProfileApplicationProxy.Name);
			foreach (Guid partitionID in base.UserProfileApplicationProxy.PartitionIDs)
			{
				ULS.SendTraceTag(1651389050u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Medium, "RatingSync: Processing items for partition {0}.", partitionID);
				SocialRatingManager socialRatingManager = new SocialRatingManager(base.UserProfileApplicationProxy, partitionID);
				if (socialRatingManager == null)
				{
					ULS.SendTraceTag(943024485u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Unexpected, "RatingSync: Could not get SocialRatingManager. Aborting rating sync timer job");
					break;
				}
				socialRatingManager.GetLastAverageSyncData(out var lastSyncTime, out var lastAverageID);
				for (int i = 0; i < BatchCount; i = checked(i + 1))
				{
					SocialRatingAverage[] ratingAveragesForUpdate = socialRatingManager.GetRatingAveragesForUpdate(lastSyncTime, lastAverageID, BatchSize);
					if (ratingAveragesForUpdate.Length == 0)
					{
						break;
					}
					SocialRatingAverage[] array = ratingAveragesForUpdate;
					foreach (SocialRatingAverage socialRatingAverage in array)
					{
						socialRatingManager.PropagateRating(socialRatingAverage);
						lastSyncTime = socialRatingAverage.LastModifiedTime;
						lastAverageID = socialRatingAverage.AverageID;
					}
					socialRatingManager.SetLastAverageSyncData(lastSyncTime, lastAverageID);
				}
			}
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(3487136u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.High, "RatingSync: Uncaught SQLException during Rating Sync.  Very likely the Social DB is read-only -  Exception: {0}", ex.ToString());
		}
		catch (Exception ex2)
		{
			ULS.SendTraceTag(913600889u, ULSCat.msoulscat_MOSS_SocialData, ULSTraceLevel.Unexpected, "RatingSync: Uncaught Exception during Rating Sync -  Exception: {0}", ex2.ToString());
		}
	}
}
