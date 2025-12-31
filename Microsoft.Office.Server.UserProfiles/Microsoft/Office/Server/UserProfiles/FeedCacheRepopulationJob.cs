using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.FeedCache;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

[Guid("E8B098D2-292F-44A9-9B91-0926D66FDE18")]
internal class FeedCacheRepopulationJob : Microsoft.Office.Server.Administration.UserProfileApplicationProxyJob
{
	private const string PersistedObjectNamePrefix = "FeedCacheRepopFullMode";

	[Persisted]
	private int maxEntitiesPerTenantPerDB = 20;

	public override string JobDisplayName => StringResourceManager.GetString("Job_FeedCacheRepopulation_Title");

	public override string JobDescription => StringResourceManager.GetString("Job_FeedCacheRepopulation_Desc");

	public override SPSchedule DefaultSchedule
	{
		get
		{
			SPMinuteSchedule sPMinuteSchedule = new SPMinuteSchedule();
			sPMinuteSchedule.Interval = 5;
			sPMinuteSchedule.BeginSecond = 30;
			return sPMinuteSchedule;
		}
	}

	public int MaxEntitiesPerTenantPerDB
	{
		get
		{
			return maxEntitiesPerTenantPerDB;
		}
		set
		{
			maxEntitiesPerTenantPerDB = value;
		}
	}

	public FeedCacheRepopulationJob()
	{
		base.IsDisabled = false;
	}

	internal FeedCacheRepopulationJob(Microsoft.Office.Server.Administration.UserProfileApplicationProxy upaProxy)
		: base(upaProxy, "FeedCacheRepopulationJob")
	{
		base.IsDisabled = false;
	}

	internal static Microsoft.Office.Server.UserProfiles.FeedCacheRepopulationJob GetJob(Microsoft.Office.Server.Administration.UserProfileApplicationProxy upaProxy)
	{
		if (upaProxy == null)
		{
			throw new ArgumentNullException("upaProxy");
		}
		return upaProxy.GetJob<Microsoft.Office.Server.UserProfiles.FeedCacheRepopulationJob>();
	}

	public override void Execute()
	{
		if (!base.IsDisabled)
		{
			if (!IsAnotherTimerJobRunning())
			{
				ULS.SendTraceTag(3674317u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, " FeedCache repopulation job begins");
				DateTime utcNow = DateTime.UtcNow;
				UpdateProgress(0);
				if (ShouldRunJob())
				{
					int feedCacheTTLHours = base.UserProfileApplicationProxy.FeedCacheTTLHours;
					ULS.SendTraceTag(3674318u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, " FeedCache repopulation job needs a full run. TTLHours: {0}", feedCacheTTLHours);
					Populate(DateTime.UtcNow.AddHours(checked(-feedCacheTTLHours)));
					SetFeedCacheRepopulationRunMode(base.UserProfileApplicationProxy, shouldRun: false);
				}
				UpdateProgress(100);
				TimeSpan timeSpan = DateTime.UtcNow.Subtract(utcNow);
				ULS.SendTraceTag(3674319u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCache repopulation job ends: {0} seconds", timeSpan.TotalSeconds);
			}
			else
			{
				ULS.SendTraceTag(3674320u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCache repopulation job skipped because there is another job running");
			}
		}
		else
		{
			ULS.SendTraceTag(3674321u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "FeedCache repopulation job is disabled.");
		}
	}

	private bool IsAnotherTimerJobRunning()
	{
		int num = 0;
		SPTimerService timerService = SPFarm.Local.TimerService;
		foreach (SPRunningJob runningJob in timerService.RunningJobs)
		{
			if (runningJob.JobDefinitionId.Equals(base.Id))
			{
				num = checked(num + 1);
			}
			if (num > 1)
			{
				break;
			}
		}
		return num > 1;
	}

	private bool ShouldRunJob()
	{
		bool flag = GetFeedCacheRepopulationRunMode();
		if (!flag)
		{
			flag = Microsoft.Office.Server.UserProfiles.LMTRepopulationJob.IsRepopulationNeeded(base.UserProfileApplicationProxy, base.Parent);
			if (flag)
			{
				SetFeedCacheRepopulationRunMode(base.UserProfileApplicationProxy, shouldRun: true);
			}
		}
		return flag;
	}

	private static Microsoft.Office.Server.UserProfiles.PersistedRepopRunMode GetPersistedRepopRunModeObject(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy)
	{
		string name = "FeedCacheRepopFullMode" + proxy.Id.ToString("N");
		Microsoft.Office.Server.UserProfiles.PersistedRepopRunMode persistedRepopRunMode = proxy.GetChild<Microsoft.Office.Server.UserProfiles.PersistedRepopRunMode>(name);
		if (persistedRepopRunMode == null)
		{
			persistedRepopRunMode = new Microsoft.Office.Server.UserProfiles.PersistedRepopRunMode(name, proxy);
			persistedRepopRunMode.Update();
		}
		return persistedRepopRunMode;
	}

	internal static void SetFeedCacheRepopulationRunMode(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy, bool shouldRun)
	{
		ULS.SendTraceTag(3674322u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "Setting feed cache repopulation mode to {0}", shouldRun);
		bool flag = false;
		int num = 0;
		int num2 = 5;
		do
		{
			try
			{
				num = checked(num + 1);
				Microsoft.Office.Server.UserProfiles.PersistedRepopRunMode persistedRepopRunModeObject = GetPersistedRepopRunModeObject(proxy);
				if (persistedRepopRunModeObject.ShouldRun != shouldRun)
				{
					persistedRepopRunModeObject.ShouldRun = shouldRun;
					persistedRepopRunModeObject.Update();
				}
				flag = true;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(3674323u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "Failed to set feed cache repopulation mode to {0} - Unexpected exception: {1}", shouldRun, ex.ToString());
				if (num >= num2)
				{
					throw;
				}
			}
		}
		while (!flag && num < num2);
		if (!flag)
		{
			ULS.SendTraceTag(3674324u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "Failed to set feed cache repopulation mode to {0} after five tries.", shouldRun);
		}
		else
		{
			ULS.SendTraceTag(3674325u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "Feed cache full repopulation mode is set to {0}", shouldRun);
		}
	}

	private bool GetFeedCacheRepopulationRunMode()
	{
		Microsoft.Office.Server.UserProfiles.PersistedRepopRunMode persistedRepopRunModeObject = GetPersistedRepopRunModeObject(base.UserProfileApplicationProxy);
		bool result = false;
		if (persistedRepopRunModeObject != null)
		{
			result = persistedRepopRunModeObject.ShouldRun;
		}
		return result;
	}

	private static bool ShouldRunOnDB(SPContentDatabase database)
	{
		bool result = false;
		if (database != null && database.Status == SPObjectStatus.Online)
		{
			result = true;
		}
		else if (database != null)
		{
			ULS.SendTraceTag(3674326u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "Skip repopulation on database {0} which is not online {1}", database.Name, database.Status);
		}
		return result;
	}

	private void Populate(DateTime earliestUTCTime)
	{
		int num = TotalContentDatabaseCount();
		if (num == 0)
		{
			ULS.SendTraceTag(3674327u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "Skip population because 0 content database");
			return;
		}
		int num2 = 0;
		SPWebServiceCollection sPWebServiceCollection = new SPWebServiceCollection(SPFarm.Local);
		foreach (SPWebService item in sPWebServiceCollection)
		{
			foreach (SPWebApplication webApplication in item.WebApplications)
			{
				if (webApplication.IsAdministrationWebApplication)
				{
					continue;
				}
				ULS.SendTraceTag(3674328u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "Processing web app {0}", webApplication.Name);
				Dictionary<Guid, Uri> mySiteHostUrlDict = new Dictionary<Guid, Uri>();
				Dictionary<Guid, bool> processedList = new Dictionary<Guid, bool>();
				foreach (SPContentDatabase contentDatabase in webApplication.ContentDatabases)
				{
					num2 = checked(num2 + 1);
					if (ShouldRunOnDB(contentDatabase))
					{
						try
						{
							ProcessContentDatabase(contentDatabase, earliestUTCTime, mySiteHostUrlDict, processedList);
						}
						catch (Exception ex)
						{
							ULS.SendTraceTag(3674329u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "Failed to populate content database {0}: {1}", contentDatabase.Name, ex.ToString());
						}
						int num3 = checked(100 * num2) / num;
						UpdateProgress((num3 > 100) ? 100 : num3);
					}
				}
				ULS.SendTraceTag(3674330u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "End of processing web app {0}", webApplication.Name);
			}
		}
	}

	private static int TotalContentDatabaseCount()
	{
		int num = 0;
		SPWebServiceCollection sPWebServiceCollection = new SPWebServiceCollection(SPFarm.Local);
		foreach (SPWebService item in sPWebServiceCollection)
		{
			foreach (SPWebApplication webApplication in item.WebApplications)
			{
				if (!webApplication.IsAdministrationWebApplication)
				{
					num = checked(num + webApplication.ContentDatabases.Count);
				}
			}
		}
		return num;
	}

	private void ProcessContentDatabase(SPContentDatabase contentDB, DateTime earliestUTCTime, Dictionary<Guid, Uri> mySiteHostUrlDict, Dictionary<Guid, bool> processedList)
	{
		if (contentDB == null)
		{
			throw new ArgumentNullException("contentDB");
		}
		if (earliestUTCTime == DateTime.MinValue)
		{
			throw new ArgumentOutOfRangeException("earliestUTCTime");
		}
		if (mySiteHostUrlDict == null)
		{
			throw new ArgumentNullException("mySiteHostUrlDict");
		}
		if (processedList == null)
		{
			throw new ArgumentNullException("processedList");
		}
		ULS.SendTraceTag(3674331u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "Start processing content database {0}", contentDB.Name);
		SPFollowableListCollection followableLists = contentDB.FollowableLists;
		Dictionary<Guid, int> tenantUserFeedCount = new Dictionary<Guid, int>();
		int num = 3;
		int populatedlistCount = 0;
		int num2 = 0;
		checked
		{
			foreach (SPFollowableList item in followableLists)
			{
				if (!(item.LastItemModifiedDate > earliestUTCTime))
				{
					break;
				}
				if (processedList.ContainsKey(item.ListId))
				{
					continue;
				}
				ULS.SendTraceTag(3674332u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "Procssing Followable list {0} ", item.ListRootFolderUrl);
				processedList[item.ListId] = true;
				bool flag = false;
				int num3 = 0;
				do
				{
					try
					{
						num3++;
						ProcessFollowableList(item, mySiteHostUrlDict, tenantUserFeedCount, ref populatedlistCount);
						flag = true;
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(3674333u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "Failed to populate FollowableList TenantId {0} SiteId {1} WebId {2} ListId {3} FolderUrl {4}. Exception: {5}", item.SiteSubscriptionId, item.SiteId, item.WebId, item.ListId, item.ListRootFolderUrl, ex.ToString());
					}
				}
				while (!flag && num3 < num);
				if (!flag)
				{
					num2++;
				}
			}
			ULS.SendTraceTag(3674334u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "End of processing content database {0}: populated lists {1}, failed lists {2}", contentDB.Name, populatedlistCount, num2);
		}
	}

	private bool ProcessFollowableList(SPFollowableList list, Dictionary<Guid, Uri> mySiteHostUrlDict, Dictionary<Guid, int> tenantUserFeedCount, ref int populatedlistCount)
	{
		bool flag = false;
		Guid guid = ((list.SiteSubscriptionId == Guid.Empty) ? SPServiceApplicationUtilities.DefaultPartitionId : list.SiteSubscriptionId);
		Microsoft.Office.Server.FeedCache.FeedCacheEntity feedCacheEntity = null;
		if (IsMySite(list.SiteSubscriptionId, mySiteHostUrlDict, list.ListRootFolderUrl) && ShouldProcessUserFeed(tenantUserFeedCount, guid))
		{
			string text = list.ListRootFolderUrl.ToString();
			string parentWebUrl = text.Remove(text.LastIndexOf("/Lists/PublishedFeed", StringComparison.OrdinalIgnoreCase));
			feedCacheEntity = new Microsoft.Office.Server.FeedCache.FeedCacheEntity(Microsoft.Office.Server.FeedCache.FeedCacheEntityType.User, list.SiteId, list.WebId, list.ListId, Guid.Empty, parentWebUrl, guid);
		}
		checked
		{
			if (feedCacheEntity != null)
			{
				Microsoft.Office.Server.FeedCache.FeedCacheManager feedCacheManager = new Microsoft.Office.Server.FeedCache.FeedCacheManager(base.UserProfileApplicationProxy, guid);
				flag = feedCacheManager.RepopulateEntity(feedCacheEntity);
				populatedlistCount++;
				IncreaseCount(tenantUserFeedCount, guid);
				ULS.SendTraceTag(3674335u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "Population ended with {0} ", flag);
			}
			return flag;
		}
	}

	private bool ShouldProcessUserFeed(Dictionary<Guid, int> tenantUserFeedCount, Guid siteSubscriptionId)
	{
		if (tenantUserFeedCount.TryGetValue(siteSubscriptionId, out var value) && value >= MaxEntitiesPerTenantPerDB)
		{
			return false;
		}
		return true;
	}

	private static void IncreaseCount(Dictionary<Guid, int> tenantUserFeedCount, Guid siteSubscriptionId)
	{
		if (!tenantUserFeedCount.TryGetValue(siteSubscriptionId, out var value))
		{
			tenantUserFeedCount[siteSubscriptionId] = 1;
		}
		else
		{
			tenantUserFeedCount[siteSubscriptionId] = checked(value + 1);
		}
	}

	private bool IsMySite(Guid siteSubscriptionId, Dictionary<Guid, Uri> mySiteHostUrlDictionary, Uri siteUri)
	{
		if (siteUri == null)
		{
			throw new ArgumentOutOfRangeException("siteUri");
		}
		if (mySiteHostUrlDictionary == null)
		{
			throw new ArgumentNullException("mySiteHostUrlDictionary");
		}
		if (siteSubscriptionId == Guid.Empty)
		{
			siteSubscriptionId = SPServiceApplicationUtilities.DefaultPartitionId;
		}
		if (!mySiteHostUrlDictionary.TryGetValue(siteSubscriptionId, out var value))
		{
			UserProfileManager userProfileManager = new UserProfileManager(base.UserProfileApplicationProxy, siteSubscriptionId);
			value = (mySiteHostUrlDictionary[siteSubscriptionId] = new Uri(userProfileManager.MySiteHostUrl));
		}
		bool result = false;
		if (SPUtility.UrlSubsumes(siteUri, value, caseSensitive: false) != -1)
		{
			result = true;
		}
		return result;
	}
}
