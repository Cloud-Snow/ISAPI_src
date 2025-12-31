using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Deployment;

internal class DeploymentRealtimeLogger
{
	private const uint MIN_INTERVAL_SECONDS = 5u;

	private DateTime m_lastLogTime;

	private IngestionTaskKey m_ingestionTaskKey;

	public Guid SharePointJobId { get; set; }

	public int TotalRetryCount { get; set; }

	public SPRealtimeLog RealtimeLogger { get; set; }

	public DeploymentRealtimeLogger()
	{
		RealtimeLogger = null;
		m_ingestionTaskKey = null;
	}

	public DeploymentRealtimeLogger(Guid jobId, int totalRetryCount, string logPath, IngestionTaskKey ingestionTaksKey)
	{
		SharePointJobId = jobId;
		RealtimeLogger = null;
		TotalRetryCount = totalRetryCount;
		if (!string.IsNullOrEmpty(logPath))
		{
			RealtimeLogger = new SPRealtimeLog(logPath);
		}
		m_ingestionTaskKey = ingestionTaksKey;
	}

	public void LogJobQueued(SPSite site, string azureContainerManifestUri, string azureContainerSourceUri)
	{
		if (RealtimeLogger != null)
		{
			Dictionary<string, string> dictionary = new Dictionary<string, string>();
			dictionary.Add("Event", "JobQueued");
			dictionary.Add("JobId", SharePointJobId.ToString());
			dictionary.Add("Time", DateTime.UtcNow.ToString(CultureInfo.InvariantCulture));
			dictionary.Add("SiteId", site.ID.ToString());
			dictionary.Add("TotalRetryCount", TotalRetryCount.ToString());
			Dictionary<string, string> kvp = dictionary;
			RealtimeLogger.AddReportToQueue(kvp);
		}
		if (m_ingestionTaskKey != null)
		{
			AzureHelperObj.IngestionTaskWriter.LogJobQueuedForIngestion(m_ingestionTaskKey, site, azureContainerManifestUri, azureContainerSourceUri);
		}
	}

	public void LogJobStart(string siteId, string siteUrl, string webId, string dbId, string subscriptionId, bool isRestart = false)
	{
		if (RealtimeLogger != null)
		{
			Dictionary<string, string> dictionary = new Dictionary<string, string>();
			dictionary.Add("Event", isRestart ? "JobRestart" : "JobStart");
			dictionary.Add("JobId", SharePointJobId.ToString());
			dictionary.Add("Time", DateTime.UtcNow.ToString(CultureInfo.InvariantCulture));
			dictionary.Add("SiteId", siteId);
			dictionary.Add("WebId", webId);
			dictionary.Add("DBId", dbId);
			dictionary.Add("FarmId", SPFarm.Local.Id.ToString());
			dictionary.Add("ServerId", SPServer.Local.Id.ToString());
			dictionary.Add("SubscriptionId", subscriptionId);
			dictionary.Add("TotalRetryCount", TotalRetryCount.ToString());
			Dictionary<string, string> kvp = dictionary;
			RealtimeLogger.AddReportToQueue(kvp);
			try
			{
				SPFarmInitializationSettings initializationSettings = SPFarm.Local.InitializationSettings;
				Dictionary<string, string> dictionary2 = new Dictionary<string, string>();
				dictionary2.Add("Event", "DJobStart");
				dictionary2.Add("JobId", SharePointJobId.ToString());
				dictionary2.Add("Time", DateTime.UtcNow.ToString(CultureInfo.InvariantCulture));
				dictionary2.Add("GridNetworkId", initializationSettings.GetValue<int>("GridNetworkId").ToString(CultureInfo.InvariantCulture));
				dictionary2.Add("GridFarmId", initializationSettings.GetValue<int>("GridFarmId").ToString(CultureInfo.InvariantCulture));
				dictionary2.Add("GridVMachineName", Environment.MachineName);
				dictionary2.Add("FarmVersion", SPFarm.Local.BuildVersion.ToString());
				dictionary2.Add("TotalRetryCount", TotalRetryCount.ToString());
				kvp = dictionary2;
				string value = string.Empty;
				try
				{
					Uri uri = new Uri(siteUrl);
					value = uri.Host;
				}
				catch
				{
				}
				kvp.Add("TenantDomain", value);
				RealtimeLogger.AddReportToDebugQueue(kvp);
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(7898704u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration job: unexpected exception trying information for debug queue. Exception: {0}", ex.Message);
			}
			m_lastLogTime = DateTime.Now;
		}
		if (m_ingestionTaskKey != null)
		{
			AzureHelperObj.IngestionTaskWriter.LogJobStart(m_ingestionTaskKey, siteId, webId, dbId);
		}
	}

	public void LogJobProgress(long filesCreated, long bytesProcessed, int objectsProcessed, uint totalErrors, uint totalWarnings, string lastObjectId, int totalExpectedSPObjects)
	{
		if (m_lastLogTime.AddSeconds(5.0).CompareTo(DateTime.Now) <= 0)
		{
			if (RealtimeLogger != null)
			{
				Dictionary<string, string> dictionary = new Dictionary<string, string>();
				dictionary.Add("Event", "JobProgress");
				dictionary.Add("JobId", SharePointJobId.ToString());
				dictionary.Add("Time", DateTime.UtcNow.ToString(CultureInfo.InvariantCulture));
				dictionary.Add("FilesCreated", filesCreated.ToString());
				dictionary.Add("BytesProcessed", bytesProcessed.ToString());
				dictionary.Add("ObjectsProcessed", objectsProcessed.ToString());
				dictionary.Add("TotalErrors", totalErrors.ToString());
				dictionary.Add("TotalWarnings", totalWarnings.ToString());
				dictionary.Add("LastSPObjectId", lastObjectId);
				dictionary.Add("TotalExpectedSPObjects", totalExpectedSPObjects.ToString());
				dictionary.Add("TotalRetryCount", TotalRetryCount.ToString());
				Dictionary<string, string> kvp = dictionary;
				RealtimeLogger.AddReportToQueue(kvp);
			}
			if (m_ingestionTaskKey != null)
			{
				AzureHelperObj.IngestionTaskWriter.LogJobProgress(m_ingestionTaskKey, filesCreated, bytesProcessed, objectsProcessed, totalErrors, totalWarnings, lastObjectId);
			}
			m_lastLogTime = DateTime.Now;
		}
	}

	public void LogJobError(string severity, IDictionary<RealTimerLoggerErrorField, string> keyErrorFields)
	{
		if (RealtimeLogger == null || keyErrorFields.Count <= 0)
		{
			return;
		}
		Dictionary<string, string> dictionary = new Dictionary<string, string>();
		dictionary.Add("Event", "Job" + severity);
		dictionary.Add("JobId", SharePointJobId.ToString());
		dictionary.Add("Time", DateTime.UtcNow.ToString(CultureInfo.InvariantCulture));
		dictionary.Add("TotalRetryCount", TotalRetryCount.ToString());
		Dictionary<string, string> dictionary2 = dictionary;
		foreach (KeyValuePair<RealTimerLoggerErrorField, string> keyErrorField in keyErrorFields)
		{
			dictionary2.Add(keyErrorField.Key.ToString(), keyErrorField.Value);
		}
		RealtimeLogger.AddReportToQueue(dictionary2);
		try
		{
			SPFarmInitializationSettings initializationSettings = SPFarm.Local.InitializationSettings;
			dictionary2["Event"] = "DJob" + severity;
			dictionary2["GridFarmId"] = initializationSettings.GetValue<int>("GridFarmId").ToString(CultureInfo.InvariantCulture);
			RealtimeLogger.AddReportToDebugQueue(dictionary2);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8791956u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration job: unexpected exception trying information for debug queue. Exception: {0}", ex.Message);
		}
	}

	public void LogJobEnd(long filesCreated, long bytesProcessed, int objectsProcessed, uint totalErrors, uint totalWarnings, string errorLogFileLocation, int totalExpectedSPObjects)
	{
		if (RealtimeLogger != null)
		{
			Dictionary<string, string> dictionary = new Dictionary<string, string>();
			dictionary.Add("Event", "JobEnd");
			dictionary.Add("JobId", SharePointJobId.ToString());
			dictionary.Add("Time", DateTime.UtcNow.ToString(CultureInfo.InvariantCulture));
			dictionary.Add("FilesCreated", filesCreated.ToString());
			dictionary.Add("BytesProcessed", bytesProcessed.ToString());
			dictionary.Add("ObjectsProcessed", objectsProcessed.ToString());
			dictionary.Add("TotalErrors", totalErrors.ToString());
			dictionary.Add("TotalWarnings", totalWarnings.ToString());
			dictionary.Add("TotalExpectedSPObjects", totalExpectedSPObjects.ToString());
			dictionary.Add("TotalRetryCount", TotalRetryCount.ToString());
			Dictionary<string, string> kvp = dictionary;
			RealtimeLogger.AddReportToQueue(kvp);
		}
		if (m_ingestionTaskKey != null)
		{
			AzureHelperObj.IngestionTaskWriter.LogJobEnd(m_ingestionTaskKey, filesCreated, bytesProcessed, objectsProcessed, totalErrors, totalWarnings, errorLogFileLocation);
		}
	}

	public void LogJobCancel()
	{
		if (RealtimeLogger != null)
		{
			Dictionary<string, string> dictionary = new Dictionary<string, string>();
			dictionary.Add("Event", "JobCancelled");
			dictionary.Add("JobId", SharePointJobId.ToString());
			dictionary.Add("Time", DateTime.UtcNow.ToString(CultureInfo.InvariantCulture));
			dictionary.Add("TotalRetryCount", TotalRetryCount.ToString());
			Dictionary<string, string> kvp = dictionary;
			RealtimeLogger.AddReportToQueue(kvp);
		}
	}

	public void ReportBotStateToDebugQueue(Dictionary<Guid, SPMigrationJobThread> jobList)
	{
		if (RealtimeLogger == null)
		{
			return;
		}
		try
		{
			Dictionary<string, string> dictionary = new Dictionary<string, string>();
			SPFarmInitializationSettings initializationSettings = SPFarm.Local.InitializationSettings;
			Dictionary<string, string> dictionary2 = new Dictionary<string, string>();
			dictionary2.Add("Event", "DBotState");
			dictionary2.Add("Time", DateTime.UtcNow.ToString(CultureInfo.InvariantCulture));
			dictionary2.Add("ThreadCount", jobList.Count.ToString());
			dictionary2.Add("ActiveJobs", string.Join(",", jobList.Keys));
			dictionary2.Add("ServerId", SPServer.Local.Id.ToString());
			dictionary2.Add("GridNetworkId", initializationSettings.GetValue<int>("GridNetworkId").ToString(CultureInfo.InvariantCulture));
			dictionary2.Add("GridFarmId", initializationSettings.GetValue<int>("GridFarmId").ToString(CultureInfo.InvariantCulture));
			dictionary2.Add("GridVMachineName", initializationSettings.GetValue<string>("GridVMachineName"));
			dictionary2.Add("EnvironmentMachineName", Environment.MachineName);
			dictionary2.Add("FarmVersion", SPFarm.Local.BuildVersion.ToString());
			dictionary = dictionary2;
			RealtimeLogger.AddReportToDebugQueue(dictionary);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8741189u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration job: unexpected exception sending timer job information for debug queue. Exception: {0}", ex.Message);
		}
	}

	public void ReportWorkItemState(SPWorkItem workItem, string message)
	{
		if (RealtimeLogger == null)
		{
			return;
		}
		try
		{
			Dictionary<string, string> dictionary = new Dictionary<string, string>();
			Dictionary<string, string> dictionary2 = new Dictionary<string, string>();
			dictionary2.Add("Event", "DWorkItemState");
			dictionary2.Add("Time", DateTime.UtcNow.ToString(CultureInfo.InvariantCulture));
			dictionary2.Add("JobId", workItem.Id.ToString());
			dictionary2.Add("DeliveryDate", workItem.DeliveryDate.ToString(CultureInfo.InvariantCulture));
			dictionary2.Add("Message", message);
			dictionary = dictionary2;
			RealtimeLogger.AddReportToDebugQueue(dictionary);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8741190u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration job: unexpected exception sending work item information for debug queue. Exception: {0}", ex.Message);
		}
	}

	public void AddDebugQueue(string debugQueue)
	{
		if (RealtimeLogger == null)
		{
			return;
		}
		try
		{
			RealtimeLogger.AddDebugQueue(debugQueue);
			ULS.SendTraceTag(7676001u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration job: succesfully added debug queue {0}", debugQueue);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7676002u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration job: unable to create debug queue {0} with exception: {1}, ignoring.", debugQueue, ex.Message);
		}
	}
}
