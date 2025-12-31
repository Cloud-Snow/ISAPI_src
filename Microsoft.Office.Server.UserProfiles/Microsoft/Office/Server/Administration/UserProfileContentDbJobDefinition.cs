using System;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Text;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Administration;

[Guid("B548669A-F454-4A8B-B4DC-2FB062A511BA")]
internal abstract class UserProfileContentDbJobDefinition : SPContentDatabaseJobDefinition
{
	private class JobInstance
	{
		public DateTime StartTime { get; set; }

		public string DatabaseName { get; set; }

		public JobInstance(DateTime startTime, string databaseName)
		{
			StartTime = startTime;
			DatabaseName = databaseName;
		}
	}

	private delegate List<JobInstance> DelegateGetSortedStartingJobList(List<JobInstance> jobs, int skip);

	private const string JobNamePrefix = "UserProfile_";

	internal abstract SPSchedule DefaultSchedule { get; }

	internal Microsoft.Office.Server.Administration.UserProfileApplicationProxy UserProfileApplicationProxy
	{
		get
		{
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(base.WebApplication);
			if (proxy == null)
			{
				throw new UserProfileApplicationNotAvailableException("UserProfileApplicationProxy Proxy is null");
			}
			return proxy;
		}
	}

	public sealed override string DisplayName
	{
		get
		{
			string text = "";
			try
			{
				text = UserProfileApplicationProxy.Name;
			}
			catch (UserProfileApplicationNotAvailableException)
			{
				text = "UserProfileApplicationProxy";
			}
			return string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("UserProfileJob_Title"), new object[2] { text, JobDisplayName });
		}
	}

	public abstract string JobDisplayName { get; }

	public sealed override string Description => JobDescription;

	public abstract string JobDescription { get; }

	protected SPJobState JobState { get; private set; }

	protected SPContentDatabase ContentDatabase { get; private set; }

	public string ContentDatabaseName => ContentDatabase.Name;

	public UserProfileContentDbJobDefinition()
	{
	}

	internal UserProfileContentDbJobDefinition(string name, SPWebApplication webApp)
		: base(FullJobName(webApp, name), webApp)
	{
	}

	private static string FullJobName(SPWebApplication webApp, string jobName)
	{
		if (null == webApp)
		{
			throw new ArgumentNullException("webApp");
		}
		if (jobName == null)
		{
			throw new ArgumentNullException("jobName");
		}
		return "UserProfile_" + jobName;
	}

	public abstract void Execute();

	public sealed override void Execute(SPContentDatabase contentDatabase, SPJobState jobState)
	{
		if (jobState == null)
		{
			throw new ArgumentNullException("jobState");
		}
		if (null == contentDatabase)
		{
			throw new ArgumentNullException("contentDatabase");
		}
		JobState = jobState;
		ContentDatabase = contentDatabase;
		if (UserProfileApplicationProxy.Status != SPObjectStatus.Online)
		{
			ULS.SendTraceTag(7627042u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UPA Proxy [{0}] for time job [{1}] is offline", UserProfileApplicationProxy.Name, base.Name);
		}
		else
		{
			Execute();
		}
	}

	protected bool IsJobThrottled(Microsoft.Office.Server.Administration.UserProfileApplication upaApp, int maximumJobsPerTimerServiceServer, int maximumJobsPerSQLServer, int maximumJobsPerFarm)
	{
		List<JobInstance> list = new List<JobInstance>();
		List<JobInstance> list2 = new List<JobInstance>();
		int num = 0;
		int num2 = 0;
		string server = ContentDatabase.Server;
		string text = ((ContentDatabase.FailoverServer != null) ? ContentDatabase.FailoverServer.Name : null);
		DateTime utcNow = DateTime.UtcNow;
		checked
		{
			foreach (SPWebApplication webApplication in SPFarm.Local.Services.GetValue<SPWebService>(string.Empty).WebApplications)
			{
				SPRunningJobCollection runningJobs = webApplication.RunningJobs;
				foreach (SPRunningJob item in runningJobs)
				{
					if (!(item.JobDefinition.GetType() == GetType()))
					{
						continue;
					}
					Guid? targetInstanceId = item.TargetInstanceId;
					DateTime startTime = item.StartTime;
					if (Math.Abs(utcNow.Subtract(item.StartTime).TotalSeconds) < 10.0)
					{
						startTime = DateTime.MaxValue;
					}
					if (!targetInstanceId.HasValue)
					{
						continue;
					}
					SPContentDatabase sPContentDatabase = base.Farm.GetObject(targetInstanceId.Value) as SPContentDatabase;
					if (!(sPContentDatabase != null))
					{
						continue;
					}
					if (IsJobCountAgainstFarmLimit(upaApp, sPContentDatabase))
					{
						num2++;
					}
					if (string.Compare(item.ServerName, Environment.MachineName, StringComparison.OrdinalIgnoreCase) == 0)
					{
						list.Add(new JobInstance(startTime, sPContentDatabase.Name));
					}
					bool flag = false;
					if (string.Compare(sPContentDatabase.Server, server, StringComparison.OrdinalIgnoreCase) == 0)
					{
						flag = true;
					}
					if (sPContentDatabase.FailoverServer != null && string.Compare(sPContentDatabase.FailoverServer.Name, server, StringComparison.OrdinalIgnoreCase) == 0)
					{
						flag = true;
					}
					if (text != null)
					{
						if (string.Compare(sPContentDatabase.Server, text, StringComparison.OrdinalIgnoreCase) == 0)
						{
							flag = true;
						}
						if (sPContentDatabase.FailoverServer != null && string.Compare(sPContentDatabase.FailoverServer.Name, text, StringComparison.OrdinalIgnoreCase) == 0)
						{
							flag = true;
						}
					}
					if (flag)
					{
						list2.Add(new JobInstance(startTime, sPContentDatabase.Name));
					}
					if (string.Compare(sPContentDatabase.Name, ContentDatabase.Name, StringComparison.OrdinalIgnoreCase) == 0)
					{
						num++;
					}
				}
			}
			if (num > 1)
			{
				ULS.SendTraceTag(8736976u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "IsJobThrottled({0}): there is already an instance of job running aginst this DB, skipping.", ContentDatabase.Name);
				return true;
			}
			if (num2 > maximumJobsPerFarm)
			{
				ULS.SendTraceTag(8736977u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "IsJobThrottled({0}): skipping sync due to total number of jobs exceeding the farm limit of {1}.", ContentDatabase.Name, maximumJobsPerFarm);
				return true;
			}
			DelegateGetSortedStartingJobList callback = GetSortedStartingJobList;
			if (IsJobThrottledInternal(list, ContentDatabase.Name, maximumJobsPerTimerServiceServer, callback))
			{
				ULS.SendTraceTag(8736978u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "IsJobThrottled({0}): skipping sync due to total number of jobs running on the Timer Service Server.", ContentDatabase.Name);
				return true;
			}
			if (IsJobThrottledInternal(list2, ContentDatabase.Name, maximumJobsPerSQLServer, callback))
			{
				ULS.SendTraceTag(8736979u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "IsJobThrottled({0}): skipping sync due to total number of jobs with matching SQL Server.", ContentDatabase.Name);
				return true;
			}
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, "IsJobThrottled({0}): throttle check passed, will execute the job:", new object[1] { ContentDatabase.Name }));
			stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, " [maximumJobsPerTimerServiceServer={0}]", new object[1] { maximumJobsPerTimerServiceServer }));
			stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, ", [maximumJobsPerSQLServer={0}]", new object[1] { maximumJobsPerSQLServer }));
			stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, ", [maximumJobsPerFarm={0}]", new object[1] { maximumJobsPerFarm }));
			stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, ", [numJobsPerTimerServiceServer={0}]", new object[1] { list.Count }));
			stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, ", [numJobsPerSQLServer={0}]", new object[1] { list2.Count }));
			stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, ", [numJobsPerFarm={0}]", new object[1] { num2 }));
			ULS.SendTraceTag(8736980u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, stringBuilder.ToString());
			return false;
		}
	}

	protected virtual bool IsJobCountAgainstFarmLimit(Microsoft.Office.Server.Administration.UserProfileApplication upaApp, SPContentDatabase cdb)
	{
		return true;
	}

	private List<JobInstance> GetSortedStartingJobList(List<JobInstance> jobs, int skip)
	{
		Dictionary<string, SPContentDatabase> dictionary = new Dictionary<string, SPContentDatabase>();
		foreach (SPWebApplication webApplication in SPFarm.Local.Services.GetValue<SPWebService>(string.Empty).WebApplications)
		{
			if (Microsoft.Office.Server.Administration.UserProfileServiceProxy.ServiceProxy.ExcludedWebApplications.Contains(webApplication.Id))
			{
				continue;
			}
			Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(webApplication);
			if (proxy == null || proxy.Id != UserProfileApplicationProxy.Id)
			{
				continue;
			}
			foreach (SPContentDatabase contentDatabase in webApplication.ContentDatabases)
			{
				dictionary.Add(contentDatabase.Name, contentDatabase);
			}
		}
		List<JobInstance> list = new List<JobInstance>();
		for (int i = skip; i < jobs.Count; i = checked(i + 1))
		{
			SPContentDatabase sPContentDatabase = dictionary[jobs[i].DatabaseName];
			list.Add(new JobInstance((sPContentDatabase != null) ? sPContentDatabase.LastProfileSyncTime : DateTime.MaxValue, jobs[i].DatabaseName));
		}
		list.Sort((JobInstance x, JobInstance y) => x.StartTime.CompareTo(y.StartTime));
		return list;
	}

	private static bool IsJobThrottledInternal(List<JobInstance> jobs, string databaseName, int maxCount, DelegateGetSortedStartingJobList callback)
	{
		if (jobs.Count <= maxCount)
		{
			return false;
		}
		jobs.Sort((JobInstance x, JobInstance y) => x.StartTime.CompareTo(y.StartTime));
		int num = 0;
		checked
		{
			for (int num2 = 0; num2 < jobs.Count && jobs[num2].StartTime < DateTime.MaxValue; num2++)
			{
				num++;
			}
			if (num >= maxCount)
			{
				return true;
			}
			List<JobInstance> list = callback(jobs, num);
			for (int num3 = 0; num3 < Math.Min(list.Count, maxCount - num); num3++)
			{
				if (string.Equals(list[num3].DatabaseName, databaseName, StringComparison.OrdinalIgnoreCase))
				{
					return false;
				}
			}
			return true;
		}
	}
}
