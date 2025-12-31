using System;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.Search.Analytics;

[Guid("02E78044-FC33-4f6f-8EC1-9CF4A65BE3C6")]
[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
internal sealed class AnalyticsEventStoreRetentionJobDefinition : SPJobDefinition
{
	private const string ScheduleString = "weekly at Mon 23:00:00";

	private const string JobDefinitionName = "AnalyticsEventStoreRetention";

	private DateTime _currentDateTime;

	public override string DisplayName => StringResourceManager.GetString(LocStringId.AnalyticsEventStoreRetentionJobDefinition_Title);

	public AnalyticsEventStoreRetentionJobDefinition()
	{
		_currentDateTime = DateTime.UtcNow;
	}

	internal AnalyticsEventStoreRetentionJobDefinition(SearchService service)
		: base("AnalyticsEventStoreRetention", service, null, SPJobLockType.Job)
	{
		base.Schedule = SPSchedule.FromString("weekly at Mon 23:00:00");
	}

	internal static void EnsureInstantiated(SearchService service)
	{
		if (service == null)
		{
			throw new ArgumentNullException("service");
		}
		AnalyticsEventStoreRetentionJobDefinition value = service.JobDefinitions.GetValue<AnalyticsEventStoreRetentionJobDefinition>("AnalyticsEventStoreRetention");
		if (null == value)
		{
			ULS.SendTraceTag(1337304u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.High, "Provisioning analytics event store retention job.");
			value = new AnalyticsEventStoreRetentionJobDefinition(service);
			value.Update(ensure: true);
		}
	}

	public override void Execute(Guid targetInstanceId)
	{
		MonitoredScopeWrapper monitoredScopeWrapper = new MonitoredScopeWrapper("AnalyticsEventStoreRetention");
		monitoredScopeWrapper.RunWithMonitoredScope(ApplyRetentionPolicy);
	}

	internal void ApplyRetentionPolicy()
	{
		try
		{
			foreach (SearchServiceApplication searchApplication in SearchService.Service.SearchApplications)
			{
				if (searchApplication == null)
				{
					continue;
				}
				if (searchApplication.Status != SPObjectStatus.Online)
				{
					ULS.SendTraceTag(1337305u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Verbose, "Skipping aplication '{0}' because application status is '{1}'.", searchApplication.Name, searchApplication.Status.ToString());
					continue;
				}
				try
				{
					RawEventStoreFileConfiguration local = RawEventStoreFileConfiguration.GetLocal(searchApplication);
					if (local != null)
					{
						ApplyRetentionPolicyCore(local);
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(1337306u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "Error running retention for analytics event strore on search app {0}.\n{1}", searchApplication.Name, ex.ToString());
				}
				try
				{
					AnalyticsReportingApi analyticsReportingApi = new AnalyticsReportingApi(searchApplication);
					analyticsReportingApi.ExpireAllAnalyticsItemData(DateTime.UtcNow.AddYears(-3));
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(2397697u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "Error running retention for analytics reporting DB on search app {0}.\n{1}", searchApplication.Name, ex2.ToString());
				}
			}
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(1337307u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "Error running retention for analytics event store.\n{0}", ex3.ToString());
		}
	}

	internal void ApplyRetentionPolicyCore(RawEventStoreFileConfiguration config)
	{
		RawEventStoreLocationCollection locationCollection = config.LocationCollection;
		foreach (RawEventStoreLocation item in locationCollection)
		{
			try
			{
				DirectoryInfo directoryInfo = new DirectoryInfo(item.UncPath);
				DirectoryInfo[] directories = directoryInfo.GetDirectories("????????", SearchOption.TopDirectoryOnly);
				DirectoryInfo[] array = directories;
				foreach (DirectoryInfo dirInfo in array)
				{
					ApplyRetentionForDirectory(config, dirInfo);
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(99590u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "AnalyticsEventStoreRetentionJobDefinition: The retention policy couldn't be applied. Error: {0}", ex.ToString());
				break;
			}
		}
	}

	private void ApplyRetentionForDirectory(RawEventStoreFileConfiguration config, DirectoryInfo dirInfo)
	{
		try
		{
			CultureInfo invariantCulture = CultureInfo.InvariantCulture;
			if (!DateTime.TryParseExact(dirInfo.Name, "yyyyMMdd", invariantCulture, DateTimeStyles.None, out var result))
			{
				ULS.SendTraceTag(99591u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "AnalyticsEventStoreRetentionJobDefinition: The folder {0} is not a valid raw event store directory.", dirInfo.Name);
				return;
			}
			double num = Math.Floor((DateTime.UtcNow - result).TotalDays);
			if (num > 0.0)
			{
				FileInfo[] files = dirInfo.GetFiles("*.log");
				for (int i = 0; i < files.Length; i++)
				{
					ApplyRetentionToFile(config, files[i]);
				}
				files = dirInfo.GetFiles("*.ext");
				for (int j = 0; j < files.Length; j++)
				{
					ApplyRetentionToFile(config, files[j]);
				}
				files = dirInfo.GetFiles();
				if (files.Length <= 0)
				{
					dirInfo.Delete();
				}
			}
		}
		catch (FormatException ex)
		{
			ULS.SendTraceTag(99592u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "AnalyticsEventStoreRetentionJobDefinition: The folder {0} is not a valid raw event store directory. Error: {1}", dirInfo.Name, ex.ToString());
		}
	}

	private void ApplyRetentionToFile(RawEventStoreFileConfiguration config, FileInfo fileInfo)
	{
		string fileNameWithoutExtension = Path.GetFileNameWithoutExtension(fileInfo.Name);
		string[] array = fileNameWithoutExtension.Split('_');
		if (array.Length < 2)
		{
			ULS.SendTraceTag(378525u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "ApplyRetentionToFile: Invalid file name: {0}", fileInfo.Name);
			return;
		}
		string s = array[0];
		if (!int.TryParse(s, out var _))
		{
			ULS.SendTraceTag(378526u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "ApplyRetentionToFile: Invalid eventTypeId in file name: {0}", fileInfo.Name);
			return;
		}
		string s2 = array[1];
		CultureInfo invariantCulture = CultureInfo.InvariantCulture;
		if (!DateTime.TryParseExact(s2, "yyyyMMddHH", invariantCulture, DateTimeStyles.None, out var result2))
		{
			ULS.SendTraceTag(378527u, ULSCat.msoulscat_SEARCH_Analytics, ULSTraceLevel.Unexpected, "ApplyRetentionToFile: Invalid datetime in file name: {0}", fileInfo.Name);
			return;
		}
		double num = Math.Floor((_currentDateTime - result2).TotalDays);
		if (num >= (double)config.ConfigurationManager.RetentionDays)
		{
			fileInfo.IsReadOnly = false;
			fileInfo.Delete();
		}
	}
}
