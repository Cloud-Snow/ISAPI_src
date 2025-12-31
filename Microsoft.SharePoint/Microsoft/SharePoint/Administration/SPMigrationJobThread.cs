using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Runtime.Serialization.Formatters.Binary;
using System.Text;
using System.Threading;
using Microsoft.SharePoint.Deployment;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

internal class SPMigrationJobThread
{
	internal const int MaxSingleObjectRetryCount = 3;

	internal const int MaxJobRetryCount = 20;

	private SPContentDatabase m_contentDatabase;

	private SPWorkItemCollection m_workItems;

	private SPWorkItem m_workItem;

	private SPJobState m_jobState;

	private uint m_updateInterval;

	private bool m_completed;

	private string m_uriDebugQueue;

	private Guid m_correlationId;

	private bool m_isDirectAzure;

	internal bool IsCompleted => m_completed;

	internal bool IsDirectAzure => m_isDirectAzure;

	internal Thread ThreadObject { get; set; }

	internal SPMigrationJobThread(SPContentDatabase contentDatabase, SPWorkItemCollection workItems, SPWorkItem workItem, SPJobState jobState, uint updateInterval, string debugQueue, Guid correlationId)
	{
		if (workItem == null)
		{
			throw new ArgumentNullException("workItem");
		}
		if (workItems == null)
		{
			throw new ArgumentNullException("workItems");
		}
		if (contentDatabase == null)
		{
			throw new ArgumentNullException("contentDatabase");
		}
		m_contentDatabase = contentDatabase;
		m_workItems = workItems;
		m_workItem = workItem;
		m_jobState = jobState;
		m_updateInterval = updateInterval;
		m_uriDebugQueue = debugQueue;
		m_completed = false;
		m_correlationId = correlationId;
		m_isDirectAzure = m_contentDatabase.EnableDirectWriteToAbs;
	}

	internal void ProcessWorkItemThread()
	{
		ULS.CorrelationCloseExistingAndStartNew(m_correlationId);
		ULS.SendTraceTag(7675996u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration job thread: Started job {0}, correlation id {1}", m_workItem.Id, m_correlationId);
		try
		{
			ProcessWorkItemThreadNoCatch();
			ULS.SendTraceTag(7675997u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration job thread: Completed job {0}", m_workItem.Id);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(7675998u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration job thread unhandled exception: Migration jobId {0}, timer job Id: {1} TargetInstanceId: {2}, with exception: {3}", m_workItem.Id, m_jobState.JobId, m_jobState.TargetInstanceId, ex.Message);
		}
		m_completed = true;
	}

	private void ProcessWorkItemThreadNoCatch()
	{
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("MigrationJob_ProcessWorkItem", TaggingUtilities.ReserveTag(6865946u), TaggingUtilities.ReserveTag(6865947u), TaggingUtilities.ReserveTag(6865948u), SPLogType.Diagnostic);
		sPReliabilityMonitor.UserLogin = m_workItem.Id.ToString();
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("CreateTime", m_workItem.Created.ToString("yyyyMMddHHmmss", CultureInfo.InvariantCulture));
		dictionary.Add("DatabaseId", m_contentDatabase.DatabaseId);
		dictionary.Add("QueueLength", m_workItems.Count);
		if (!TryGetMigrationWorkItemPayload(m_workItem, m_jobState, sPReliabilityMonitor, dictionary, out var spMigrationWorkItemPayload))
		{
			ULS.SendTraceTag(8943828u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Failed to get the migration work item payload");
			return;
		}
		if (!SPContentDatabaseJobDefinition.CanProcessContentDatabase(m_contentDatabase))
		{
			string output = string.Format(CultureInfo.InvariantCulture, "Content database {0} is not available for processing.", new object[1] { m_contentDatabase.DatabaseId });
			ULS.SendTraceTag(7484163u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Monitorable, output);
			WriteUnexpectedFatalErrorToLog(spMigrationWorkItemPayload, m_workItem.Id, SPResource.GetString("ContentDbNotAvailable"));
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7484164u), "Cannot process content database");
			return;
		}
		Guid guid = Guid.Empty;
		SPSite sPSite = null;
		try
		{
			using (sPSite = new SPSite(m_workItem.SiteId, SPUserToken.SystemAccount))
			{
				try
				{
					if (sPSite.SiteSubscription != null)
					{
						guid = sPSite.SiteSubscription.Id;
					}
					sPReliabilityMonitor.SiteSubscriptionId = guid;
					if (sPSite.ReadOnly)
					{
						string output2 = string.Format(CultureInfo.InvariantCulture, "Site {0} is currently in a read only state. Deleting work item {1}.", new object[2] { m_workItem.SiteId, m_workItem.Id });
						ULS.SendTraceTag(8943828u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Monitorable, output2);
						m_workItem.Delete();
						WriteUnexpectedFatalErrorToLog(spMigrationWorkItemPayload, m_workItem.Id, SPResource.GetString("DeleteJobUponSiteReadonly", sPSite.Url));
						sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(7484166u), "Deleting work item because site is in readonly state", dictionary);
						return;
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceTag(6865945u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Monitorable, "Failed to get migration job site readonly state. Workitem id: {0} Created on: {1} SiteId: {2} DBId: {3} ProcessingBatchSize: {4} Error details: {5} ", m_workItem.Id, m_workItem.Created, m_workItem.SiteId, m_contentDatabase.DatabaseId, m_workItems.ProcessingBatchSize, ex.Message);
					if (MarketplaceUtilities.IsCriticalException(ex))
					{
						throw;
					}
				}
				bool flag = false;
				SPImportSettings sPImportSettings = InitImportSettings(m_workItem, spMigrationWorkItemPayload, guid, m_contentDatabase.Id);
				try
				{
					SPImport sPImport = new SPImport(sPImportSettings);
					sPImport.Settings.Logger.JobId = sPImport.Settings.JobId;
					sPImport.Settings.Logger.AzureQueueReportUri = sPImport.Settings.AzureQueueReportUri;
					sPImport.Settings.AzureQueueDebugUri = m_uriDebugQueue;
					ULS.SendTraceTag(0u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration Parem: JobId: {0}, ContainerManifestUri: {1}, ContainerSourceUri: {2}, QueueReportUri {3}, QueueDebugUri {4}", sPImport.Settings.JobId, sPImport.Settings.AzureContainerManifestUri, sPImport.Settings.AzureContainerSourceUri, sPImport.Settings.AzureQueueReportUri, sPImport.Settings.AzureQueueDebugUri);
					sPImport.Run();
					dictionary.Add("ObjectsTotal", sPImport.ObjectsTotal);
					dictionary.Add("ObjectsProcessed", sPImport.ObjectsProcessed);
					dictionary.Add("FilesCreated", sPImport.Settings.Logger.Statistics.FilesCreated);
					dictionary.Add("BytesProcessed", sPImport.Settings.Logger.Statistics.ByteProcessed);
					dictionary.Add("ImportErrors", sPImport.Settings.Logger.Statistics.Errors);
					dictionary.Add("ImportWarnings", sPImport.Settings.Logger.Statistics.Warnings);
					ULS.SendTraceTag(7675999u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration Throughput: {0} Total Object, {1} Object Processed, {2} Files Created, {3} Bytes Processed, {4} Import Error, {5} Import Warning", sPImport.ObjectsTotal, sPImport.ObjectsProcessed, sPImport.Settings.Logger.Statistics.FilesCreated, sPImport.Settings.Logger.Statistics.ByteProcessed, sPImport.Settings.Logger.Statistics.Errors, sPImport.Settings.Logger.Statistics.Warnings);
				}
				catch (Exception ex2)
				{
					if (DeploymentLogger.IsExpectedFailure(ex2))
					{
						sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(0u), ex2, dictionary);
					}
					else
					{
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6865951u), ex2, dictionary);
					}
					ULS.SendTraceTag(6553754u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Unexpected, "Migration: Prime import failed for SiteUrl: {0}, error message: {1}, jobId: {2}", sPImportSettings.SiteUrl, ex2.Message, m_workItem.Id);
					if (DeploymentLogger.IsCatastrophicSystemError(ex2) && ThreadObject != null)
					{
						flag = true;
						SPMigrationJobDefinition.UpdateWorkItemOnAbort(m_workItem, ex2.Message);
						ULS.SendTraceTag(0u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration: Abort migration job {0}, thread {1} due to catastrophic system error: {2}.", m_workItem.Id, ThreadObject.ManagedThreadId, ex2.Message);
						ThreadObject.Abort();
					}
				}
				finally
				{
					if (!flag && sPImportSettings.UseBlob == BlobType.Blob)
					{
						ULS.SendTraceTag(6553755u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration: Copying import job log to customer Azure BLOB Storage for SiteUrl: {0}, Job ID:{1}", sPImportSettings.SiteUrl, m_workItem.Id);
						try
						{
							UploadLogsToAzure(sPImportSettings);
						}
						catch (Exception ex3)
						{
							ULS.SendTraceTag(6553756u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Unexpected, "Migration: Failed to copy import log to customer Azure Blob Storage for SiteUrl: {0}, Job ID: {1}, error message: {2}", sPImportSettings.SiteUrl, m_workItem.Id, ex3.Message);
							sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6865952u), ex3, dictionary);
						}
					}
					if (EnsureMaintenanceLogFeature(sPSite, m_workItem.Id))
					{
						string fileNameWithoutExtension = Path.GetFileNameWithoutExtension(sPImportSettings.LogFilePath);
						string strUrl = string.Format(CultureInfo.InvariantCulture, "_catalogs/MaintenanceLogs/{0}.txt", new object[1] { fileNameWithoutExtension });
						ULS.SendTraceTag(6553759u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration: Copying import job log to site collection Maintenance Logs gallery for SiteUrl: {0}, Job ID:{1}", sPImportSettings.SiteUrl, m_workItem.Id);
						try
						{
							SPWeb rootWeb = sPSite.RootWeb;
							SPFile file = rootWeb.GetFile(strUrl);
							using FileStream file2 = File.OpenRead(sPImportSettings.LogFilePath);
							file.SaveBinary(file2);
						}
						catch (Exception ex4)
						{
							ULS.SendTraceTag(6553760u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Unexpected, "Migration: Failed to copy import log to site collection Maintenance Logs gallery for SiteUrl: {0}, Job ID: {1}, error message: {2}", sPImportSettings.SiteUrl, m_workItem.Id, ex4.Message);
						}
					}
				}
			}
		}
		catch (Exception ex5)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(0u), ex5, dictionary);
			throw;
		}
		ULS.SendTraceTag(6842389u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration Ended processing: {0}, timer job Id: {1} TargetInstanceId: {2}", m_workItem.Id, m_jobState.JobId, m_jobState.TargetInstanceId);
		sPReliabilityMonitor.Success(dictionary);
		m_workItem.Delete();
	}

	private bool TryGetMigrationWorkItemPayload(SPWorkItem workItem, SPJobState jobState, SPReliabilityMonitor monitor, Dictionary<string, object> props, out SPMigrationWorkItemPayload spMigrationWorkItemPayload)
	{
		spMigrationWorkItemPayload = null;
		ULS.SendTraceTag(6553751u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Medium, "Migration Started processing: {0}, timer job Id: {1} TargetInstanceId: {2}", m_workItem.Id, jobState.JobId, jobState.TargetInstanceId);
		try
		{
			using MemoryStream serializationStream = new MemoryStream(m_workItem.BinaryPayload);
			BinaryFormatter binaryFormatter = new BinaryFormatter();
			spMigrationWorkItemPayload = binaryFormatter.Deserialize(serializationStream) as SPMigrationWorkItemPayload;
			int version = spMigrationWorkItemPayload.version;
			if (version > 3)
			{
				ULS.SendTraceTag(6553752u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Unexpected, "We have payload for migration job changed that is for later version is currently running for SiteID: {0}, jobId: {1} posponing the job until later", m_workItem.SiteId, m_workItem.Id);
				monitor.ExpectedFailure(TaggingUtilities.ReserveTag(6865949u), "Scheduled migration work version is greater than the current version of the machine. ", props);
				return false;
			}
			if (version < 3)
			{
				switch (version)
				{
				default:
				{
					string output = $"Unhandled payload version is encountered: {version}. Expected version is: {3}";
					ULS.SendTraceTag(7959308u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Unexpected, output);
					WriteUnexpectedFatalErrorToLog(spMigrationWorkItemPayload, m_workItem.Id, SPResource.GetString("UnhandledPayloadVersion"));
					monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(7959309u), "Unhandled payload version is encountered", props);
					return false;
				}
				case 1:
				case 2:
				case 3:
					break;
				}
			}
			if (!ShouldRetryJob(spMigrationWorkItemPayload))
			{
				m_workItem.Delete();
				string output2 = string.Format(CultureInfo.InvariantCulture, "Aborted migration job because it reaches max retry count: last object retry count is {0}, allowable max retry count is {1}; total job retry count is {2}, allowable max job retry count is {3}.", spMigrationWorkItemPayload.totalLastObjectRetryCount, 3, spMigrationWorkItemPayload.totalJobRetryCount, 20);
				ULS.SendTraceTag(7628484u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.High, output2);
				string errorMessage = SPResource.GetString("AbortJobUponMaxRetry", spMigrationWorkItemPayload.totalLastObjectRetryCount, 3, spMigrationWorkItemPayload.totalJobRetryCount, 20);
				WriteUnexpectedFatalErrorToLog(spMigrationWorkItemPayload, m_workItem.Id, errorMessage);
				monitor.ExpectedFailure(TaggingUtilities.ReserveTag(7959310u), "Aborted migration job because it reaches max retry count", props);
				return false;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(6553753u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Unexpected, "Cannot create payload (import) for migration work item for SiteID: {0}, error message: {1}, jobId: {2}", m_workItem.SiteId, ex.Message, m_workItem.Id);
			monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6865950u), ex, props);
			if (spMigrationWorkItemPayload != null && spMigrationWorkItemPayload.azureContainerManifestUri != null)
			{
				WriteUnexpectedFatalErrorToLog(spMigrationWorkItemPayload, m_workItem.Id, SPResource.GetString("FailAndRetry"));
			}
			return false;
		}
		return true;
	}

	private void WriteUnexpectedFatalErrorToLog(SPMigrationWorkItemPayload workItemPayload, Guid workItemId, string errorMessage)
	{
		string azureContainerManifestUri = workItemPayload.azureContainerManifestUri;
		string azureQueueReportUri = workItemPayload.azureQueueReportUri;
		IngestionTaskKey ingestionKey = workItemPayload.ingestionKey;
		string text = $"{GetBaseFileLogName(workItemId)}.err";
		using (MemoryStream memoryStream = new MemoryStream())
		{
			byte[] bytes = Encoding.UTF8.GetBytes(errorMessage);
			memoryStream.Write(bytes, 0, bytes.Length);
			memoryStream.Position = 0L;
			AzureHelperObj azureHelperObj = new AzureHelperObj();
			azureHelperObj.UploadFromStream(azureContainerManifestUri, memoryStream, text);
		}
		DeploymentRealtimeLogger deploymentRealtimeLogger = new DeploymentRealtimeLogger(workItemId, workItemPayload.totalJobRetryCount, azureQueueReportUri, ingestionKey);
		deploymentRealtimeLogger.LogJobError(DeploymentLogSeverity.FatalError.ToString(), new Dictionary<RealTimerLoggerErrorField, string> { 
		{
			RealTimerLoggerErrorField.Message,
			errorMessage
		} });
		deploymentRealtimeLogger.LogJobEnd(0L, 0L, 0, 1u, 0u, text, 0);
	}

	private SPImportSettings InitImportSettings(SPWorkItem workItem, SPMigrationWorkItemPayload spMigrationWorkItemPayload, Guid subscriptionId, Guid dbId)
	{
		SPImportSettings sPImportSettings = new SPImportSettings();
		sPImportSettings.AzureHelper = new AzureHelperObj();
		sPImportSettings.AzureContainerSourceUri = spMigrationWorkItemPayload.azureContainerSourceUri;
		sPImportSettings.AzureContainerManifestUri = spMigrationWorkItemPayload.azureContainerManifestUri;
		sPImportSettings.AzureQueueReportUri = spMigrationWorkItemPayload.azureQueueReportUri;
		sPImportSettings.IngestionTaskKey = spMigrationWorkItemPayload.ingestionKey;
		sPImportSettings.SiteUrl = spMigrationWorkItemPayload.siteUrl;
		sPImportSettings.SiteId = workItem.SiteId;
		sPImportSettings.WebId = workItem.WebId;
		sPImportSettings.JobId = workItem.Id;
		sPImportSettings.SubscriptionId = subscriptionId;
		sPImportSettings.DbId = dbId;
		string baseFileLogName = GetBaseFileLogName(workItem.Id);
		string path = string.Format(CultureInfo.InvariantCulture, "{0}.log", new object[1] { baseFileLogName });
		string path2 = string.Format(CultureInfo.InvariantCulture, "{0}.err", new object[1] { baseFileLogName });
		string path3 = string.Format(CultureInfo.InvariantCulture, "{0}.wrn", new object[1] { baseFileLogName });
		string localMachineRegistryValue = SPUtilityInternal.GetLocalMachineRegistryValue(SPUtilityInternal.VKEY_FPSEVer + "\\WSS", "logdir");
		localMachineRegistryValue = Environment.ExpandEnvironmentVariables(localMachineRegistryValue);
		sPImportSettings.LogFilePath = Path.Combine(localMachineRegistryValue, path);
		sPImportSettings.ErrorLogFilePath = Path.Combine(localMachineRegistryValue, path2);
		sPImportSettings.WarningLogFilePath = Path.Combine(localMachineRegistryValue, path3);
		sPImportSettings.IncludeSecurity = SPIncludeSecurity.All;
		sPImportSettings.UserInfoDateTime = SPImportUserInfoDateTimeOption.ImportAll;
		sPImportSettings.RetainObjectIdentity = true;
		sPImportSettings.CommandLineVerbose = false;
		sPImportSettings.HaltOnNonfatalError = false;
		sPImportSettings.HaltOnWarning = false;
		sPImportSettings.FileCompression = false;
		sPImportSettings.SuppressAfterEvents = true;
		sPImportSettings.ActivateSolutions = false;
		sPImportSettings.UpdateVersions = SPUpdateVersions.Overwrite;
		sPImportSettings.IgnoreWebParts = true;
		sPImportSettings.PreserveDeletedUserMetadataReferences = true;
		sPImportSettings.UseConstrainedXSDValidation = true;
		sPImportSettings.MigrationJobWorkItem = workItem;
		sPImportSettings.LastObjectId = spMigrationWorkItemPayload.lastObjectId;
		sPImportSettings.LastObjectRetryCount = spMigrationWorkItemPayload.totalLastObjectRetryCount;
		sPImportSettings.TotalJobRetryCount = spMigrationWorkItemPayload.totalJobRetryCount;
		sPImportSettings.LastManifestContentMD5 = spMigrationWorkItemPayload.lastManifestContentMD5;
		sPImportSettings.LastManifestFileName = spMigrationWorkItemPayload.lastManifestFilename;
		sPImportSettings.CheckpointUpdateIntervalInSec = m_updateInterval;
		_ = spMigrationWorkItemPayload.lastObjectId;
		sPImportSettings.InRetryMode = spMigrationWorkItemPayload.lastObjectId != Guid.Empty;
		return sPImportSettings;
	}

	private string GetBaseFileLogName(Guid workItemId)
	{
		DateTime utcNow = DateTime.UtcNow;
		return string.Format(CultureInfo.InvariantCulture, "Import-{0}-{1:D4}{2:D2}{3:D2}-{4:D2}{5:D2}{6:D2}-{7}", workItemId, utcNow.Year, utcNow.Month, utcNow.Day, utcNow.Hour, utcNow.Minute, utcNow.Second, utcNow.Millisecond);
	}

	private void UploadLogsToAzure(SPImportSettings spImportSettings)
	{
		using (FileStream stm = File.OpenRead(spImportSettings.LogFilePath))
		{
			spImportSettings.AzureHelper.UploadFromStream(spImportSettings.AzureContainerManifestUri, stm, Path.GetFileName(spImportSettings.LogFilePath));
		}
		if (File.Exists(spImportSettings.ErrorLogFilePath))
		{
			using FileStream stm2 = File.OpenRead(spImportSettings.ErrorLogFilePath);
			spImportSettings.AzureHelper.UploadFromStream(spImportSettings.AzureContainerManifestUri, stm2, Path.GetFileName(spImportSettings.ErrorLogFilePath));
		}
		if (File.Exists(spImportSettings.WarningLogFilePath))
		{
			using (FileStream stm3 = File.OpenRead(spImportSettings.WarningLogFilePath))
			{
				spImportSettings.AzureHelper.UploadFromStream(spImportSettings.AzureContainerManifestUri, stm3, Path.GetFileName(spImportSettings.WarningLogFilePath));
			}
		}
	}

	private bool EnsureMaintenanceLogFeature(SPSite site, Guid workItemId)
	{
		try
		{
			Guid maintenanceLogs = FeatureIds.MaintenanceLogs;
			Version version = Version.Parse("15.0.1.0");
			ULS.SendTraceTag(6553761u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Verbose, "Migration: Ensuring maintenance log feature for SiteUrl: {0}, Job ID: {1}", site.RootWeb.Url, workItemId);
			SPFeature sPFeature = site.RootWeb.Features[maintenanceLogs];
			if (sPFeature == null)
			{
				ULS.SendTraceTag(6553762u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Verbose, "Migration: Attempting to activate maintenance log feature for SiteUrl: {0}, Job ID: {1}", site.RootWeb.Url, workItemId);
				site.RootWeb.Features.Add(maintenanceLogs);
			}
			else if (sPFeature.Version < version)
			{
				ULS.SendTraceTag(6553763u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Verbose, "Migration: Attempting to deactivate maintenance log feature for update to new version for SiteUrl: {0}, Job ID: {1}", site.RootWeb.Url, workItemId);
				site.RootWeb.Features.Remove(maintenanceLogs);
				ULS.SendTraceTag(6553792u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Verbose, "Migration: Attempting to reactivate maintenance log feature for SiteUrl: {0}, Job ID: {1}", site.RootWeb.Url, workItemId);
				site.RootWeb.Features.Add(maintenanceLogs);
			}
			return true;
		}
		catch (SPException ex)
		{
			ULS.SendTraceTag(6553793u, ULSCat.msoulscat_WSS_Migration, ULSTraceLevel.Verbose, "Migration: Could not ensure maintenance log feature. Logging to site collection cannot occur forSiteUrl: {0}, Job ID: {1}, error message: {2}", site.RootWeb.Url, workItemId, ex.Message);
			return false;
		}
	}

	private bool ShouldRetryJob(SPMigrationWorkItemPayload payload)
	{
		if (payload != null)
		{
			_ = payload.lastObjectId;
			if (payload.lastObjectId != Guid.Empty && (payload.totalLastObjectRetryCount >= 3 || payload.totalJobRetryCount >= 20))
			{
				return false;
			}
		}
		return true;
	}
}
