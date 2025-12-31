using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.FeedCache;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

[Guid("2B28E9E5-DDD2-426B-81FC-91E76D32515E")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
internal class LMTRepopulationJob : Microsoft.Office.Server.Administration.UserProfileApplicationProxyJob
{
	[Persisted]
	private bool m_repopulationNeeded;

	[Persisted]
	private DateTime m_lastsuccessfullRunTime = DateTime.MinValue;

	public override string JobDisplayName => StringResourceManager.GetString("Job_LMTRepopulation_Title");

	public override string JobDescription => StringResourceManager.GetString("Job_LMTRepopulation_Desc");

	public override SPSchedule DefaultSchedule
	{
		get
		{
			SPMinuteSchedule sPMinuteSchedule = new SPMinuteSchedule();
			sPMinuteSchedule.Interval = 5;
			return sPMinuteSchedule;
		}
	}

	internal bool RepopulationNeeded
	{
		get
		{
			return m_repopulationNeeded;
		}
		set
		{
			m_repopulationNeeded = value;
		}
	}

	internal DateTime LastsuccessfullRunTime
	{
		get
		{
			return m_lastsuccessfullRunTime;
		}
		set
		{
			m_lastsuccessfullRunTime = value;
		}
	}

	public LMTRepopulationJob()
	{
		base.IsDisabled = false;
	}

	internal LMTRepopulationJob(Microsoft.Office.Server.Administration.UserProfileApplicationProxy upaProxy)
		: base(upaProxy, "LMTRepopulationJob")
	{
		base.IsDisabled = false;
	}

	internal static Microsoft.Office.Server.UserProfiles.LMTRepopulationJob GetLMTRepopulationJob(Microsoft.Office.Server.Administration.UserProfileApplicationProxy upaProxy)
	{
		if (upaProxy == null)
		{
			throw new ArgumentNullException("upaProxy");
		}
		return upaProxy.GetJob<Microsoft.Office.Server.UserProfiles.LMTRepopulationJob>();
	}

	public override void Execute()
	{
		try
		{
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy.UPAConnectionMode connectedUpaMode = base.UserProfileApplicationProxy.GetConnectedUpaMode();
			if (connectedUpaMode == Microsoft.Office.Server.Administration.UserProfileApplicationProxy.UPAConnectionMode.CrossGeo)
			{
				ULS.SendTraceTag(2159194u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "LMTRepopulationJob.Execute - The job is not needed as this UPAProxy (id: {0}) is connected to a X-Geo UPA", base.UserProfileApplicationProxyId);
				return;
			}
			DateTime utcNow = DateTime.UtcNow;
			bool flag = false;
			bool flag2 = IsRepopulationNeeded();
			if (flag2)
			{
				Microsoft.Office.Server.UserProfiles.FeedCacheRepopulationJob.SetFeedCacheRepopulationRunMode(base.UserProfileApplicationProxy, shouldRun: true);
			}
			if (RepopulationNeeded || flag2)
			{
				ULS.SendTraceTag(2159195u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "LMTRepopulationJob.Execute - Repopulation is needed, let's start.");
				RepopulationNeeded = true;
				Update();
				flag = DoRepopulation(fullRepopulation: true, LastsuccessfullRunTime);
			}
			else
			{
				flag = DoRepopulation(fullRepopulation: false, LastsuccessfullRunTime);
			}
			if (!flag)
			{
				ULS.SendTraceTag(1074331u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "LMTRepopulationJob.DoRepopulation - Unable to send LMT entries to remote farm");
				RepopulationNeeded = true;
			}
			else if (!RepopulationNeeded)
			{
				ULS.SendTraceTag(2159196u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "LMTRepopulationJob.Execute - Repopulation is done.");
				LastsuccessfullRunTime = utcNow;
			}
			ULS.SendTraceTag(2159197u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "LMTRepopulationJob.Execute - Job is exiting after saving its state.");
			Update();
			if (flag)
			{
				return;
			}
			throw new UserProfileException(StringResourceManager.GetString("UserProfilePowerShell_RepopulationFailed"));
		}
		catch (Exception ex)
		{
			ULSEvent.eventSpsFeedCacheLMTRepopulationFailed.Send(ex.Message);
			ULS.SendTraceTag(2434957u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.High, "LMTRepopulationJob.Execute - Unexpected exception: {0}", ex.ToString());
			throw;
		}
	}

	internal bool DoRepopulation(bool fullRepopulation, DateTime lastSuccessfullRunTime)
	{
		Microsoft.Office.Server.FeedCache.FeedCacheLMTRepopulationStatus oldStatus = base.JobState["RepStatus"] as Microsoft.Office.Server.FeedCache.FeedCacheLMTRepopulationStatus;
		bool result = false;
		int num = 0;
		using (Microsoft.Office.Server.FeedCache.IFeedCacheLMTRepopulationEnumerator feedCacheLMTRepopulationEnumerator = new Microsoft.Office.Server.FeedCache.LMTRepopulationEnumerator(TimeSpan.FromHours(base.UserProfileApplicationProxy.FeedCacheLMTTTLDeltaHours), oldStatus, fullRepopulation, lastSuccessfullRunTime))
		{
			List<KeyValuePair<Microsoft.Office.Server.FeedCache.FeedCacheEntity, Microsoft.Office.Server.FeedCache.LMTEntry>> list = new List<KeyValuePair<Microsoft.Office.Server.FeedCache.FeedCacheEntity, Microsoft.Office.Server.FeedCache.LMTEntry>>();
			while (feedCacheLMTRepopulationEnumerator.MoveNext())
			{
				num = checked(num + 1);
				list.Add(feedCacheLMTRepopulationEnumerator.Current);
				if (list.Count >= 1000)
				{
					if (!SendLMTEntries(list, feedCacheLMTRepopulationEnumerator.Status))
					{
						result = false;
						break;
					}
					if (base.JobState.ShouldStop)
					{
						break;
					}
				}
			}
			if (!SendLMTEntries(list, feedCacheLMTRepopulationEnumerator.Status))
			{
				result = false;
			}
			result = true;
		}
		if (base.JobState.ShouldStop)
		{
			ULS.SendTraceTag(2159198u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "LMTRepopulationJob.DoRepopulation - The job was paused, we'll resume the operation when the job is resumed.");
			RepopulationNeeded = true;
		}
		else
		{
			ULS.SendTraceTag(2159199u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "LMTRepopulationJob.DoRepopulation - The job was completed successfully. Sent {0} LMT entries.", num);
			RepopulationNeeded = false;
		}
		return result;
	}

	private bool IsRepopulationNeeded()
	{
		return IsRepopulationNeeded(base.UserProfileApplicationProxy, base.Parent);
	}

	internal static bool IsRepopulationNeeded(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy, SPPersistedObject parent)
	{
		bool flag = false;
		using (Microsoft.Office.Server.UserProfiles.FeedCacheServiceClient feedCacheServiceClient = proxy.GetFeedCacheServiceClient())
		{
			flag = feedCacheServiceClient.IsRepopulationNeeded(parent.Id);
		}
		ULS.SendTraceTag(2159200u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "LMTRepopulationJob.IsRepopulationNeeded - FeedCacheServer.IsRepopulationNeeded returned {0} ", flag);
		return flag;
	}

	private bool SendLMTEntries(List<KeyValuePair<Microsoft.Office.Server.FeedCache.FeedCacheEntity, Microsoft.Office.Server.FeedCache.LMTEntry>> listEntries, Microsoft.Office.Server.FeedCache.FeedCacheLMTRepopulationStatus currentStatus)
	{
		using (Microsoft.Office.Server.UserProfiles.FeedCacheServiceClient feedCacheServiceClient = base.UserProfileApplicationProxy.GetFeedCacheServiceClient())
		{
			if (currentStatus.IsFullRepopulation || listEntries.Count > 0)
			{
				ULS.SendTraceTag(1372365u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Medium, "LMTRepopulationJob.SendLMTEntries - sending {0} LMT entries", listEntries.Count);
				try
				{
					if (!feedCacheServiceClient.BulkLMTUpdate(base.Parent.Id, listEntries))
					{
						return false;
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1372366u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Unexpected, "LMTRepopulationJob.SendLMTEntries - BulkLMTUpdate failed with exception {0}", ex);
					throw;
				}
			}
			else
			{
				ULS.SendTraceTag(2421127u, ULSCat.msoulscat_SPS_FeedCache, ULSTraceLevel.Verbose, "LMTRepopulationJob.SendLMTEntries - not sending any entries");
			}
		}
		base.JobState["RepStatus"] = currentStatus;
		Update();
		listEntries.Clear();
		return true;
	}
}
