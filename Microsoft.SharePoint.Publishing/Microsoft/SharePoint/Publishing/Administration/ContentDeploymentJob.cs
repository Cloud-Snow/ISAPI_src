using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.ObjectModel;
using System.Globalization;
using System.IO;
using System.Net;
using System.Security.AccessControl;
using System.Security.Permissions;
using System.Security.Principal;
using System.Threading;
using System.Web.Services.Protocols;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Security;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Deployment;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Publishing.Internal.Administration;
using Microsoft.SharePoint.Publishing.Internal.CodeBehind;
using Microsoft.SharePoint.Publishing.Internal.Xml;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Administration;

/// <summary>Defines details of a content deployment job. </summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ContentDeploymentJob : DisposableListItemWrapper
{
	internal static class FieldNames
	{
		internal const string Name = "Name";

		internal const string Title = "Title";

		internal const string Description = "Description";

		internal const string IdGuid = "ItemId_Guid";

		internal const string Type = "Type";

		internal const string ExportMethodType = "ExportMethodType";

		internal const string ExportObjects = "ExportObjects";

		internal const string PathId = "PathId";

		internal const string TimerJobId = "TimerJobId";

		internal const string LastRunTime = "LastRunTime";

		internal const string LastStatus = "LastStatus";

		internal const string LastStatusMessage = "LastStatusMessage";

		internal const string LastReportId = "LastReportId";

		internal const string LastRemoteJobId = "LastRemoteJobId";

		internal const string LastExportChangeToken = "LastExportChangeToken";

		internal const string LastAsyncRunJobId = "LastAsyncRunJobId";

		internal const string IsEnabled = "IsEnabled";

		internal const string IsQuickDeployJob = "IsQuickDeployJob";

		internal const string NotificationSettings = "NotificationSettings";

		internal const string NotificationEmailAddresses = "NotificationEmailAddresses";

		internal const string RemoteJobIncludeUserInfoDateTime = "RemoteJobIncludeUserInfoDateTime";

		internal const string RemoteJobIncludeSecurity = "RemoteJobIncludeSecurity";

		internal const string RemoteJobDestinationServerUrl = "RemoteJobDestinationServerUrl";

		internal const string RemoteJobDestinationSiteCollection = "RemoteJobDestinationSiteCollection";

		internal const string RemoteEnableEventReceivers = "RemoteEnableEventReceivers";

		internal const string LastSuccessfulDeployTime = "LastSuccessfulDeployTime";
	}

	internal static class DeprecatedFieldNames
	{
		internal const string RemoteJobIncludeAuthorEditInfo = "RemoteJobIncludeAuthorEditInfo";

		internal const string Id = "ItemId";
	}

	internal static class QuickDeploy
	{
		internal static class ItemsList
		{
			internal static class FieldNames
			{
				internal const string Title = "Title";

				internal const string JobId = "JobId";

				internal const string ItemType = "ItemType";

				internal const string ItemUrl = "ItemUrl";
			}

			internal const string ListName = "Quick Deploy Items";
		}

		internal static SPList GetQuickDeployItemsList(SPWeb rootWeb)
		{
			SPList result = null;
			try
			{
				result = Store.GetListByUrl(rootWeb, "Quick Deploy Items");
			}
			catch (SPException)
			{
				ULS.SendTraceTag(830039919u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.High, "QuickDeploy.GetQuickDeployItemsList could not find '{0}' in web '{1}'", "Quick Deploy Items", rootWeb.Url);
			}
			return result;
		}
	}

	private delegate void JobItemUpdateMethod(ContentDeploymentJob job);

	private enum ContentDeploymentJobSQMType
	{
		QuickDeploy,
		ScopedFull,
		ScopedIncremental,
		NonScopedFull,
		NonScopedIncremental
	}

	private class JobProgressUpdater : IDisposable
	{
		private const int RemoteImportStatusUpdateThreshold = 480;

		private const int InitialTimerTickInterval = 30000;

		private ContentDeploymentJob job;

		private SPDeployment deploymentOperation;

		private Timer timer;

		private SPDeploymentEventArgs currentProgressInfo;

		private Queue<ReportMessage> errors;

		private bool isImport;

		private int timerProcessing;

		private DateTime lastReportUpdateTime = DateTime.MinValue;

		private int remoteImportObjectsImported;

		private int currentTimerTickInterval;

		private DateTime startTime;

		internal JobProgressUpdater(ContentDeploymentJob inJob, SPDeployment inDeploymentOperation)
		{
			if (inJob == null)
			{
				throw new ArgumentNullException("inJob");
			}
			if (inDeploymentOperation == null)
			{
				throw new ArgumentNullException("inDeploymentOperation");
			}
			SPExport sPExport = inDeploymentOperation as SPExport;
			SPImport sPImport = inDeploymentOperation as SPImport;
			if (sPExport == null && sPImport == null)
			{
				ULS.SendTraceTag(913322035u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Unexpected, "ContentDeploymentJob.JobProgressUpdater.ctor(): JobName='{0}'. Unexpected deploymentOperation: '{1}'.", inJob.Name, inDeploymentOperation.GetType().FullName);
				throw new ArgumentException("inDeploymentOperation");
			}
			job = inJob;
			deploymentOperation = inDeploymentOperation;
			isImport = sPImport != null;
			currentTimerTickInterval = 30000;
			startTime = DateTime.UtcNow;
			deploymentOperation.Canceled += deploymentOperation_Canceled;
			deploymentOperation.Completed += deploymentOperation_Completed;
			deploymentOperation.Error += deploymentOperation_Error;
			deploymentOperation.Started += deploymentOperation_Started;
			deploymentOperation.ProgressUpdated += deploymentOperation_ProgressUpdated;
			if (isImport)
			{
				((SPImport)deploymentOperation).ObjectImported += deploymentOperation_ObjectImported;
			}
			job.RefetchListItem();
			timer = new Timer(TimerTick, null, currentTimerTickInterval, currentTimerTickInterval);
		}

		private void deploymentOperation_ObjectImported(object sender, SPObjectImportedEventArgs e)
		{
			if (lastReportUpdateTime.AddSeconds(480.0) <= DateTime.UtcNow)
			{
				ULS.SendTraceTag(1630829108u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.JobProgressUpdater.JobProgressUpdater_ObjectImported(): JobName='{0}'. Prime's ProgressUpdated was not received in a while, updating last report time", job.Name);
				UpdateProgress(new SPDeploymentEventArgs(SPDeploymentStatus.InProgress, checked(remoteImportObjectsImported + 1), 0, null));
			}
		}

		private void deploymentOperation_ProgressUpdated(object sender, SPDeploymentEventArgs e)
		{
			UpdateProgress(e);
		}

		private void deploymentOperation_Started(object sender, SPDeploymentEventArgs e)
		{
			UpdateProgress(e);
		}

		private void deploymentOperation_Completed(object sender, SPDeploymentEventArgs e)
		{
			UpdateProgress(e);
		}

		private void deploymentOperation_Canceled(object sender, SPDeploymentEventArgs e)
		{
			UpdateProgress(e);
		}

		private void deploymentOperation_Error(object sender, SPDeploymentErrorEventArgs errorEventArg)
		{
			ReportMessage reportMessage = new ReportMessage();
			switch (errorEventArg.ErrorType)
			{
			case SPDeploymentErrorType.Information:
				reportMessage.Severity = MessageSeverity.Informational;
				break;
			case SPDeploymentErrorType.Warning:
				reportMessage.Severity = MessageSeverity.Warning;
				break;
			default:
				reportMessage.Severity = MessageSeverity.Error;
				break;
			}
			if (errorEventArg.DeploymentObject is SPExportObject)
			{
				reportMessage.ObjectName = ((SPExportObject)errorEventArg.DeploymentObject).Url;
			}
			else if (errorEventArg.DeploymentObject is SPImportObject)
			{
				reportMessage.ObjectName = ((SPImportObject)errorEventArg.DeploymentObject).SourceUrl;
			}
			reportMessage.Phase = job.LastStatus.ToString();
			reportMessage.Title = errorEventArg.ErrorMessage;
			reportMessage.Recommendation = errorEventArg.Recommendation;
			Queue<ReportMessage> queue = Interlocked.Exchange(ref errors, null);
			if (queue == null)
			{
				queue = new Queue<ReportMessage>();
			}
			queue.Enqueue(reportMessage);
			Interlocked.Exchange(ref errors, queue);
		}

		private void UpdateProgress(SPDeploymentEventArgs e)
		{
			lastReportUpdateTime = DateTime.UtcNow;
			AdjustTimerIntervalIfNeeded();
			Interlocked.Exchange(ref currentProgressInfo, e);
		}

		private void AdjustTimerIntervalIfNeeded()
		{
			long num = checked(DateTime.UtcNow.Ticks - startTime.Ticks);
			int num2 = 30000;
			num2 = ((num < 18000000000L) ? 30000 : ((num < 36000000000L) ? 60000 : ((num < 72000000000L) ? 120000 : ((num >= 144000000000L) ? 480000 : 240000))));
			if (currentTimerTickInterval < num2)
			{
				ULS.SendTraceTag(1668166963u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.JobProgressUpdater.AdjustTimerIntervalIfNeeded() - Encreasing timer tick interval. Time from start:{0}(ticks), Current interval:{1}(millisecs), new interval:{2} (millisecs)", num, currentTimerTickInterval, num2);
				currentTimerTickInterval = num2;
				timer.Change(currentTimerTickInterval, currentTimerTickInterval);
			}
		}

		private void EnsureLastReport(ref ContentDeploymentJobReport report)
		{
			if (report == null)
			{
				report = job.GetJobsReportForProgressUpdate();
			}
		}

		private void TimerTick(object state)
		{
			if (Interlocked.CompareExchange(ref timerProcessing, 1, 0) == 0)
			{
				try
				{
					ULS.SendTraceTag(1668166964u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.JobProgressUpdater.TimerTick() - analyzing if there are any progress changes reported");
					ContentDeploymentJobReport report = null;
					try
					{
						SPDeploymentEventArgs e = Interlocked.Exchange(ref currentProgressInfo, null);
						if (e != null)
						{
							ULS.SendTraceTag(1668166965u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.JobProgressUpdater.TimerTick() - updating with progress data: ObjectTotal={0}, ObjectsProcessed={1}", e.ObjectsTotal, e.ObjectsProcessed);
							EnsureLastReport(ref report);
							if (!isImport)
							{
								if (job.IsTestRun)
								{
									report.ExportedObjectCount = e.ObjectsTotal;
									report.ImportedObjectCount = e.ObjectsTotal;
								}
								else
								{
									report.ExportedObjectCount = e.ObjectsProcessed;
								}
							}
							else
							{
								report.ImportedObjectCount = e.ObjectsProcessed;
								remoteImportObjectsImported = e.ObjectsProcessed;
							}
							report.EndTime = DateTime.UtcNow;
						}
						else
						{
							ULS.SendTraceTag(1668166966u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.JobProgressUpdater.TimerTick() - there is no new progress data at the moment.");
						}
						Queue<ReportMessage> queue = Interlocked.Exchange(ref errors, null);
						if (queue != null)
						{
							ULS.SendTraceTag(1668166967u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.JobProgressUpdater.TimerTick() - adding errors to report. Count={0}.", queue.Count);
							EnsureLastReport(ref report);
							while (queue.Count > 0)
							{
								report.AddReportMessage(queue.Dequeue());
							}
						}
						report?.Update();
						return;
					}
					finally
					{
						if (report != null)
						{
							report.Dispose();
							report = null;
						}
					}
				}
				catch (Exception ex)
				{
					ULS.SendTraceWithCallStackTag(1668166968u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Unexpected, "ContentDeploymentJob.JobProgressUpdater.TimerTick() : caught exception '{0}'", ex.ToString());
					ULS.SendExceptionTag(1668166969u, ULSCat.msoulscat_CMS_ContentPropagation, ex);
					return;
				}
				finally
				{
					Interlocked.Exchange(ref timerProcessing, 0);
				}
			}
			ULS.SendTraceTag(1668167009u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.JobProgressUpdater.TimerTick() - another instance is still running, skipping this callout...");
		}

		public void Dispose()
		{
			if (timer != null)
			{
				using (WaitHandle waitHandle = new AutoResetEvent(initialState: false))
				{
					timer.Dispose(waitHandle);
					waitHandle.WaitOne();
				}
				timer = null;
				TimerTick(null);
			}
			if (deploymentOperation != null)
			{
				deploymentOperation.Canceled -= deploymentOperation_Canceled;
				deploymentOperation.Completed -= deploymentOperation_Completed;
				deploymentOperation.Error -= deploymentOperation_Error;
				deploymentOperation.Started -= deploymentOperation_Started;
				deploymentOperation.ProgressUpdated -= deploymentOperation_ProgressUpdated;
				if (isImport)
				{
					((SPImport)deploymentOperation).ObjectImported -= deploymentOperation_ObjectImported;
				}
				deploymentOperation = null;
			}
			job = null;
			currentProgressInfo = null;
			errors = null;
		}
	}

	private class CancelChecker : IDisposable
	{
		private const uint CancelCheckGracePeriod = 60u;

		private bool wasCancelled;

		private DateTime lastStatusCheck;

		private SPDeployment deploymentOperation;

		private ContentDeploymentJob job;

		private bool deploymentOperationCancelled;

		internal bool WasDeploymentOperationCancelled => deploymentOperationCancelled;

		internal CancelChecker(ContentDeploymentJob theJob)
			: this(theJob, null)
		{
		}

		internal CancelChecker(ContentDeploymentJob theJob, SPDeployment theDeploymentOperation)
		{
			if (theJob == null)
			{
				throw new ArgumentNullException("theJob");
			}
			if (theDeploymentOperation == null)
			{
				job = theJob;
			}
			else
			{
				job = GetInstance(theJob.Id);
			}
			lastStatusCheck = DateTime.MinValue;
			deploymentOperation = theDeploymentOperation;
			SubscribeToStatusUpdate();
		}

		internal bool IsJobMarkedForCancel()
		{
			if (wasCancelled)
			{
				return true;
			}
			if (lastStatusCheck.AddSeconds(60.0) < DateTime.UtcNow)
			{
				wasCancelled = job.IsJobMarkedForCancel();
				lastStatusCheck = DateTime.UtcNow;
				return wasCancelled;
			}
			return false;
		}

		public void Dispose()
		{
			UnSubscribeFromStatusUpdate();
			if (deploymentOperation != null && job != null)
			{
				job.Dispose();
			}
			deploymentOperation = null;
			job = null;
		}

		private void SubscribeToStatusUpdate()
		{
			if (deploymentOperation != null)
			{
				deploymentOperation.ProgressUpdated += deploymentOperation_ProgressUpdated;
				deploymentOperation.Canceled += deploymentOperation_Cancel;
			}
		}

		private void UnSubscribeFromStatusUpdate()
		{
			if (deploymentOperation != null)
			{
				deploymentOperation.ProgressUpdated -= deploymentOperation_ProgressUpdated;
				deploymentOperation.Canceled -= deploymentOperation_Cancel;
			}
		}

		private void deploymentOperation_ProgressUpdated(object sender, SPDeploymentEventArgs e)
		{
			if (IsJobMarkedForCancel() && deploymentOperation != null)
			{
				deploymentOperation.Cancel();
			}
		}

		private void deploymentOperation_Cancel(object sender, SPDeploymentEventArgs e)
		{
			deploymentOperationCancelled = true;
		}
	}

	private const string CreatedSnapshot = "CreatedSnapshotProperty";

	private const string UseSqlSnapshot = "UseSqlSnapshotProperty";

	private const string DefaultBaseFileName = "ExportedFiles.cab";

	internal const string DefaultQuickDeploySchedule = "every 15 minutes between 0 and 59";

	internal const string DefaultScheduleForNewJob = "yearly at Dec 31 01:00:00";

	internal const string QuickDeployJobs = "QuickDeployJobs";

	internal const string QuickDeployJobsKey = "QuickDeployJobsKey";

	private const string PrimeLogsSubFolder = "ImportExportLogs";

	private const string ImportLogFileTemplate = "ImportLog_{0}.{1}";

	private const string ExportLogFileTemplate = "ExportLog_{0}.{1}";

	private const string LogFileExtension = "log";

	internal const int SoapRequestTimeoutThreshold = 100000;

	internal const int DefaultYear = 2000;

	internal const int DefaultMonth = 1;

	internal const int DefaultDay = 1;

	internal const int DefaultHour = 3;

	internal const int DefaultMinute = 0;

	internal const int DefaultSecond = 0;

	private const string HostingSupportEnabledKey = "IsHostingSupportEnabled";

	private const string TimerJobNameTemplate = "ContentDeploymentJobDefinition: {0}";

	private SPListItem jobItem;

	private bool isNewlyCreated;

	private SPJobDefinition timerJob;

	private ContentDeploymentPath path;

	private Collection<SPExportObject> exportObjects;

	private ContentDeploymentJobReport jobReport;

	private JobReportHelper reportHelper;

	private ContentDeploymentJobCollection parentCollection;

	private static readonly object MultipleJobsPerPathCheckLock = new object();

	private ContentDeploymentJobOverrideSettings overrideSettings;

	private SPExportSettings exportSettings;

	private SPImportSettings importSettingsBeingUsed;

	private SPImport importObjectBeingUsed;

	private SavedCacheSettings savedCacheSetings;

	private string destinationRootWebUrl;

	private string destinationSiteUrl;

	private Collection<Guid> savedQuickDeployJobs;

	private string sourceContentDatabaseName;

	private string sourceContentDatabaseServer;

	private static readonly Dictionary<Guid, bool> alreadyRunningJobs = new Dictionary<Guid, bool>();

	private static readonly object RunningJobsLock = new object();

	private static bool defaultRemoteFileCompression = true;

	private static string propertyRemoteFileCompression = "RemoteFileCompression";

	private static string propertyRemoteSourceJobId = "RemoteSourceJobId";

	private ContentDeploymentJobSQMType SQMDeploymentJobType
	{
		get
		{
			if (IsQuickDeployJob)
			{
				return ContentDeploymentJobSQMType.QuickDeploy;
			}
			bool flag = false;
			bool flag2 = false;
			if (OverrideSettings != null)
			{
				if (OverrideSettings.ExportMethod == SPExportMethodType.ExportChanges && OverrideSettings.ExportChangesSinceDate > DateTime.MinValue)
				{
					flag = true;
				}
			}
			else if (ExportMethod == SPExportMethodType.ExportChanges && LastRunTime > DateTime.MinValue)
			{
				flag = true;
			}
			if (ExportObjects != null && ExportObjects.Count != 0 && ExportObjects[0].Type != SPDeploymentObjectType.Site)
			{
				flag2 = true;
			}
			if (flag2)
			{
				if (flag)
				{
					return ContentDeploymentJobSQMType.ScopedIncremental;
				}
				return ContentDeploymentJobSQMType.ScopedFull;
			}
			if (flag)
			{
				return ContentDeploymentJobSQMType.NonScopedIncremental;
			}
			return ContentDeploymentJobSQMType.NonScopedFull;
		}
	}

	private uint SQMDeploymentJobFlags
	{
		get
		{
			ContentDeploymentJobReport contentDeploymentJobReport = TryGetJobsLastReport();
			if (contentDeploymentJobReport == null)
			{
				return 0u;
			}
			bool flag = contentDeploymentJobReport.Status == ContentDeploymentJobStatus.Success;
			double value = (double)contentDeploymentJobReport.ContentSize / 1048576.0;
			uint num = CommonUtilities.ConvertToValidSQMValue(value, 11);
			double value2 = (double)contentDeploymentJobReport.ImportedObjectCount / 100.0;
			uint num2 = 0u;
			num2 = CommonUtilities.ConvertToValidSQMValue(value2, 20);
			return checked((uint)(flag ? 1 : 0)) | (num << 1) | (num2 << 12);
		}
	}

	private uint SQMDeploymentJobTotalTime
	{
		get
		{
			ContentDeploymentJobReport contentDeploymentJobReport = TryGetJobsLastReport();
			if (contentDeploymentJobReport == null)
			{
				return 0u;
			}
			TimeSpan timeSpan = contentDeploymentJobReport.EndTime.Subtract(contentDeploymentJobReport.StartTime);
			if (timeSpan.Minutes < 0)
			{
				return 0u;
			}
			return checked((uint)timeSpan.Minutes);
		}
	}

	internal ContentDeploymentJobOverrideSettings OverrideSettings
	{
		get
		{
			return overrideSettings;
		}
		set
		{
			overrideSettings = value;
		}
	}

	internal override SPListItem ListItem => jobItem;

	/// <summary>Gets or sets the name of this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object.</summary>
	/// <returns>The string that includes the name of this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" />.</returns>
	public string Name
	{
		get
		{
			object obj = jobItem["Name"];
			if (obj != null)
			{
				return obj.ToString();
			}
			return string.Empty;
		}
		set
		{
			ValidateJobName(value);
			jobItem["Name"] = value;
			jobItem["Title"] = value;
		}
	}

	/// <summary>Gets or sets text that describes this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object.</summary>
	/// <returns>A string that describes this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object.</returns>
	public string Description
	{
		get
		{
			object obj = jobItem["Description"];
			if (obj != null)
			{
				return obj.ToString();
			}
			return string.Empty;
		}
		set
		{
			jobItem["Description"] = value;
		}
	}

	/// <summary>Gets the GUID for this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object.</summary>
	/// <returns>The GUID for this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" />.</returns>
	public Guid Id
	{
		get
		{
			return new Guid(jobItem["ItemId_Guid"].ToString());
		}
		private set
		{
			jobItem["ItemId_Guid"] = value;
		}
	}

	internal Guid PathId
	{
		get
		{
			if (JobType != ContentDeploymentJobType.ServerToServer)
			{
				return Guid.Empty;
			}
			return new Guid(jobItem["PathId"].ToString());
		}
		private set
		{
			if (!isNewlyCreated)
			{
				throw new ArgumentException(Resources.GetString("ErrorCannotChangePathForCDJob"));
			}
			jobItem["PathId"] = value;
		}
	}

	/// <summary>Gets or sets the path for this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object.</summary>
	/// <returns>The path for this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" />.</returns>
	public ContentDeploymentPath Path
	{
		get
		{
			if (path == null)
			{
				if (JobType != ContentDeploymentJobType.ServerToServer)
				{
					return null;
				}
				if (!PathId.Equals(Guid.Empty))
				{
					path = ContentDeploymentPath.GetInstance(PathId);
				}
			}
			return path;
		}
		set
		{
			CommonUtilities.ConfirmNotNull(value, "path");
			if (!isNewlyCreated || path != null)
			{
				throw new ArgumentException(Resources.GetString("ErrorCannotChangePathForCDJob"));
			}
			PathId = value.Id;
		}
	}

	/// <summary>Gets or sets type information for this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object.</summary>
	/// <returns>The type information for the <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object. </returns>
	public ContentDeploymentJobType JobType
	{
		get
		{
			return (ContentDeploymentJobType)int.Parse(jobItem["Type"].ToString(), CultureInfo.InvariantCulture);
		}
		set
		{
			jobItem["Type"] = (int)value;
		}
	}

	/// <summary>Gets or sets the export method for this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object.</summary>
	/// <returns>A value of the <see cref="T:Microsoft.SharePoint.Deployment.SPExportMethodType" /> enumeration.</returns>
	public SPExportMethodType ExportMethod
	{
		get
		{
			return (SPExportMethodType)int.Parse(jobItem["ExportMethodType"].ToString(), CultureInfo.InvariantCulture);
		}
		set
		{
			jobItem["ExportMethodType"] = (int)value;
		}
	}

	public ContentDeploymentSqlSnapshotSetting SqlSnapshotSetting
	{
		get
		{
			if (jobItem.Properties.Contains("UseSqlSnapshotProperty"))
			{
				object obj = jobItem.Properties["UseSqlSnapshotProperty"];
				if (obj != null && (int)obj == 1)
				{
					return ContentDeploymentSqlSnapshotSetting.CreateNew;
				}
			}
			return ContentDeploymentSqlSnapshotSetting.None;
		}
		set
		{
			jobItem.Properties["UseSqlSnapshotProperty"] = (int)value;
		}
	}

	private string CreatedSnapshotName
	{
		get
		{
			if (jobItem.Properties.Contains("CreatedSnapshotProperty"))
			{
				return jobItem.Properties["CreatedSnapshotProperty"] as string;
			}
			return null;
		}
		set
		{
			if (value == null)
			{
				if (jobItem.Properties.Contains("CreatedSnapshotProperty"))
				{
					jobItem.Properties.Remove("CreatedSnapshotProperty");
				}
			}
			else
			{
				jobItem.Properties["CreatedSnapshotProperty"] = value;
			}
		}
	}

	/// <summary>Gets a collection of objects that is exported in the content deployment job. </summary>
	/// <returns>The collection of objects that is exported in the content deployment job.</returns>
	public Collection<SPExportObject> ExportObjects
	{
		get
		{
			if (exportObjects == null)
			{
				object obj = jobItem["ExportObjects"];
				if (obj == null)
				{
					exportObjects = new Collection<SPExportObject>();
				}
				else
				{
					string text = obj.ToString();
					if (string.IsNullOrEmpty(text))
					{
						exportObjects = new Collection<SPExportObject>();
					}
					else
					{
						exportObjects = CommonUtilities.DeserializeObjectFromXml<Collection<SPExportObject>>(text);
					}
				}
			}
			return exportObjects;
		}
	}

	private bool IsTestRun
	{
		get
		{
			if (OverrideSettings != null)
			{
				return OverrideSettings.TestRun;
			}
			return false;
		}
	}

	/// <summary>Gets or sets the timer service GUID for the <see cref="T:Microsoft.SharePoint.Administration.SPJobDefinition" /> object that is associated with this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object.</summary>
	/// <returns>The timer service GUID for the <see cref="T:Microsoft.SharePoint.Administration.SPJobDefinition" />.</returns>
	public Guid TimerJobDefinitionId
	{
		get
		{
			ValidateStatusIsNotNewlyCreated("get_TimerJobDefinitionId()");
			object obj = jobItem["TimerJobId"];
			if (obj != null)
			{
				return new Guid(obj.ToString());
			}
			return Guid.Empty;
		}
		private set
		{
			jobItem["TimerJobId"] = value;
		}
	}

	/// <summary>Gets or sets the timer service for the <see cref="T:Microsoft.SharePoint.Administration.SPJobDefinition" /> object.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.Administration.SPJobDefinition" /> that is associated with this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object.</returns>
	public SPJobDefinition TimerJobDefinition
	{
		get
		{
			if (timerJob == null)
			{
				ValidateStatusIsNotNewlyCreated("get_TimerJobDefinition()");
				SPJobDefinitionCollection jobDefinitions = GetJobDefinitions();
				timerJob = jobDefinitions.GetValue<ContentDeploymentJobDefinition>(TimerJobDefinitionId);
			}
			return timerJob;
		}
		private set
		{
			CommonUtilities.ConfirmNotNull(value, "TimerJobDefinition");
			timerJob = value;
		}
	}

	/// <summary>Gets the parent collection for this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object.</summary>
	/// <returns>The parent collection for this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" />.</returns>
	public ContentDeploymentJobCollection ParentCollection => parentCollection;

	/// <summary>Gets reports from the <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJobReportCollection" /> object for this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJobReportCollection" /> for this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJobCollection" />.</returns>
	public ContentDeploymentJobReportCollection Reports
	{
		get
		{
			SPList cDReportsList = DeploymentFeatureHandler.GetCDReportsList(jobItem.ParentList.ParentWeb);
			SPQuery camlQuery = CamlHelper.GetCamlQuery(CamlQueryHelper.OperationType.Eq, "JobId_Guid", SPFieldType.Guid, Id.ToString(), "StartTime", sortAscending: true);
			SPListItemCollection items = cDReportsList.GetItems(camlQuery);
			return new ContentDeploymentJobReportCollection(items);
		}
	}

	/// <summary>Gets the next date and time that this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object runs.</summary>
	/// <returns>The next date and time that this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object runs.</returns>
	public DateTime NextRunTime
	{
		get
		{
			if (TimerJobDefinition == null)
			{
				return DateTime.MaxValue;
			}
			return TimerJobDefinition.Schedule.NextOccurrence(DateTime.Now);
		}
	}

	/// <summary>Gets or sets the last date and time that this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object was run.</summary>
	/// <returns>Date and time that this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object was last run.</returns>
	public DateTime LastRunTime
	{
		get
		{
			object obj = jobItem["LastRunTime"];
			if (obj != null)
			{
				return DateTime.SpecifyKind((DateTime)obj, DateTimeKind.Utc);
			}
			return DateTime.MinValue;
		}
		private set
		{
			if (value.Equals(DateTime.MinValue))
			{
				jobItem["LastRunTime"] = null;
			}
			else
			{
				jobItem["LastRunTime"] = value;
			}
		}
	}

	/// <summary>Gets or sets the last status code for this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object.</summary>
	/// <returns>The last status code for this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" />.</returns>
	public ContentDeploymentJobStatus LastStatus
	{
		get
		{
			return (ContentDeploymentJobStatus)Enum.Parse(typeof(ContentDeploymentJobStatus), jobItem["LastStatus"].ToString(), ignoreCase: true);
		}
		private set
		{
			jobItem["LastStatus"] = (int)value;
		}
	}

	/// <summary>Gets or sets the last status message for this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object.</summary>
	/// <returns>The last status message for <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" />.</returns>
	public string LastStatusMessage
	{
		get
		{
			object obj = jobItem["LastStatusMessage"];
			if (obj != null)
			{
				return obj.ToString();
			}
			return string.Empty;
		}
		private set
		{
			jobItem["LastStatusMessage"] = value;
		}
	}

	/// <summary>Gets or sets the date and time that this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object was successfully deployed.</summary>
	/// <returns>The last date and time that this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> was successfully deployed.</returns>
	public DateTime LastSuccessfulDeploymentTime
	{
		get
		{
			object obj = jobItem["LastSuccessfulDeployTime"];
			if (obj != null)
			{
				return DateTime.SpecifyKind((DateTime)obj, DateTimeKind.Utc);
			}
			return DateTime.MinValue;
		}
		private set
		{
			if (value.Equals(DateTime.MinValue))
			{
				jobItem["LastSuccessfulDeployTime"] = null;
			}
			else
			{
				jobItem["LastSuccessfulDeployTime"] = value;
			}
		}
	}

	/// <summary>Gets the <see cref="P:Microsoft.SharePoint.SPListItem.UniqueId" /> for the most recent report.</summary>
	/// <returns>The <see cref="P:Microsoft.SharePoint.SPListItem.UniqueId" /> for the most recent report.</returns>
	public Guid LastReportId
	{
		get
		{
			object obj = jobItem["LastReportId"];
			if (obj != null)
			{
				return new Guid(obj.ToString());
			}
			return Guid.Empty;
		}
		private set
		{
			jobItem["LastReportId"] = value.ToString("B", CultureInfo.InvariantCulture);
		}
	}

	internal Guid LastRemoteJobId
	{
		get
		{
			object obj = jobItem["LastRemoteJobId"];
			if (!string.IsNullOrEmpty((string)obj))
			{
				return new Guid(obj.ToString());
			}
			return Guid.Empty;
		}
		private set
		{
			jobItem["LastRemoteJobId"] = value.ToString("B", CultureInfo.InvariantCulture);
		}
	}

	internal Guid LastAsyncRunJobId
	{
		get
		{
			object obj = jobItem["LastAsyncRunJobId"];
			if (!string.IsNullOrEmpty((string)obj))
			{
				return new Guid(obj.ToString());
			}
			return Guid.Empty;
		}
		private set
		{
			jobItem["LastAsyncRunJobId"] = value.ToString("B", CultureInfo.InvariantCulture);
		}
	}

	internal string LastExportChangeToken
	{
		get
		{
			object obj = jobItem["LastExportChangeToken"];
			if (!string.IsNullOrEmpty((string)obj))
			{
				return obj.ToString();
			}
			return null;
		}
		private set
		{
			jobItem["LastExportChangeToken"] = value?.ToString();
		}
	}

	/// <summary>Gets or sets the most recent report for this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object.</summary>
	/// <returns>The most recent report for this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object.</returns>
	public ContentDeploymentJobReport LastReport
	{
		get
		{
			if (jobReport == null)
			{
				jobReport = GetJobsReport();
			}
			return jobReport;
		}
		private set
		{
			CommonUtilities.ConfirmNotNull(value, "LastReport");
			jobReport = value;
			jobReport.ReportHelper = reportHelper;
		}
	}

	/// <summary>Gets the value that determines whether this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object occurs only once or is recurring.</summary>
	/// <returns>A value that determines whether this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> occurs only once or is recurring. </returns>
	public bool IsRecurring
	{
		get
		{
			bool result = false;
			if (TimerJobDefinition != null && !(TimerJobDefinition.Schedule is SPOneTimeSchedule))
			{
				result = true;
			}
			return result;
		}
	}

	/// <summary>Gets or sets the value that determines whether this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object is enabled.</summary>
	/// <returns>The value that determines whether this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> is enabled or disabled. </returns>
	public bool IsEnabled
	{
		get
		{
			object fieldValue = jobItem["IsEnabled"];
			return Store.GetBooleanFromWssBooleanFieldValue(fieldValue);
		}
		set
		{
			jobItem["IsEnabled"] = Store.GetWssBooleanFieldValueFromBoolean(value);
			if (!isNewlyCreated && TimerJobDefinition != null)
			{
				TimerJobDefinition.IsDisabled = !value;
			}
		}
	}

	/// <summary>Gets or sets a value that determines whether this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object is a Quick Deploy job.</summary>
	/// <returns>The value that determines whether this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> is a Quick Deploy job.</returns>
	public bool IsQuickDeployJob
	{
		get
		{
			object fieldValue = jobItem["IsQuickDeployJob"];
			return Store.GetBooleanFromWssBooleanFieldValue(fieldValue);
		}
		internal set
		{
			jobItem["IsQuickDeployJob"] = Store.GetWssBooleanFieldValueFromBoolean(value);
		}
	}

	/// <summary>Gets or sets notification settings for this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object.</summary>
	/// <returns>The notification settings for this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object.</returns>
	public ContentDeploymentNotificationSettings NotificationSettings
	{
		get
		{
			object obj = jobItem["NotificationSettings"];
			if (obj == null)
			{
				return ContentDeploymentNotificationSettings.None;
			}
			return (ContentDeploymentNotificationSettings)int.Parse(obj.ToString(), CultureInfo.InvariantCulture);
		}
		set
		{
			jobItem["NotificationSettings"] = (int)value;
		}
	}

	/// <summary>Gets or sets the e-mail addresses of individuals who receive notification e-mails about this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object.</summary>
	/// <returns>The e-mail addresses of individuals who receive notification e-mails about this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" />.</returns>
	public string NotificationEmailAddresses
	{
		get
		{
			object obj = jobItem["NotificationEmailAddresses"];
			if (obj != null)
			{
				return obj.ToString();
			}
			return string.Empty;
		}
		set
		{
			if (!string.IsNullOrEmpty(value))
			{
				CommonUtilities.ValidateEmailAddresses(value);
			}
			jobItem["NotificationEmailAddresses"] = value;
		}
	}

	public bool HostingSupportEnabled
	{
		get
		{
			if (JobType == ContentDeploymentJobType.RemoteImport)
			{
				throw new InvalidOperationException();
			}
			return CommonUtilities.GetIntProperty(jobItem.Properties, "IsHostingSupportEnabled", 0) == 1;
		}
		set
		{
			if (JobType == ContentDeploymentJobType.RemoteImport)
			{
				throw new InvalidOperationException();
			}
			CommonUtilities.SetIntProperty(jobItem.Properties, "IsHostingSupportEnabled", value ? 1 : 0);
		}
	}

	internal Uri RemoteJobDestinationServerUri
	{
		get
		{
			if (JobType != ContentDeploymentJobType.RemoteImport)
			{
				throw new InvalidOperationException();
			}
			object obj = jobItem["RemoteJobDestinationServerUrl"];
			return new Uri((obj == null) ? string.Empty : obj.ToString());
		}
		set
		{
			if (JobType != ContentDeploymentJobType.RemoteImport)
			{
				throw new InvalidOperationException();
			}
			CommonUtilities.ConfirmNotNull(value, "RemoteJobDestinationServerUri");
			string value2 = value.ToString();
			CommonUtilities.ConfirmNotNullOrEmpty(value2, "RemoteJobDestinationServerUri");
			jobItem["RemoteJobDestinationServerUrl"] = value2;
		}
	}

	internal string RemoteJobDestinationSiteCollection
	{
		get
		{
			if (JobType != ContentDeploymentJobType.RemoteImport)
			{
				throw new InvalidOperationException();
			}
			object obj = jobItem["RemoteJobDestinationSiteCollection"];
			if (obj != null)
			{
				return obj.ToString();
			}
			return string.Empty;
		}
		set
		{
			if (JobType != ContentDeploymentJobType.RemoteImport)
			{
				throw new InvalidOperationException();
			}
			CommonUtilities.ConfirmNotNull(value, "RemoteJobDestinationSiteCollection");
			string value2 = value.ToString();
			CommonUtilities.ConfirmNotNullOrEmpty(value2, "RemoteJobDestinationSiteCollection");
			jobItem["RemoteJobDestinationSiteCollection"] = value2;
		}
	}

	internal string RemoteJobDestinationSiteUrl
	{
		get
		{
			Uri uri = new Uri(RemoteJobDestinationServerUri, RemoteJobDestinationSiteCollection);
			return uri.ToString();
		}
	}

	internal SPImportUserInfoDateTimeOption RemoteJobIncludeUserInfoDateTime
	{
		get
		{
			if (JobType != ContentDeploymentJobType.RemoteImport)
			{
				throw new InvalidOperationException();
			}
			return (SPImportUserInfoDateTimeOption)int.Parse(jobItem["RemoteJobIncludeUserInfoDateTime"].ToString(), CultureInfo.InvariantCulture);
		}
		set
		{
			if (JobType != ContentDeploymentJobType.RemoteImport)
			{
				throw new InvalidOperationException();
			}
			jobItem["RemoteJobIncludeUserInfoDateTime"] = (int)value;
		}
	}

	internal SPIncludeSecurity RemoteJobIncludeSecurity
	{
		get
		{
			if (JobType != ContentDeploymentJobType.RemoteImport)
			{
				throw new InvalidOperationException();
			}
			return (SPIncludeSecurity)int.Parse(jobItem["RemoteJobIncludeSecurity"].ToString(), CultureInfo.InvariantCulture);
		}
		set
		{
			if (JobType != ContentDeploymentJobType.RemoteImport)
			{
				throw new InvalidOperationException();
			}
			jobItem["RemoteJobIncludeSecurity"] = (int)value;
		}
	}

	internal bool RemoteEnableEventReceivers
	{
		get
		{
			if (JobType != ContentDeploymentJobType.RemoteImport)
			{
				throw new InvalidOperationException();
			}
			object fieldValue = jobItem["RemoteEnableEventReceivers"];
			return Store.GetBooleanFromWssBooleanFieldValue(fieldValue);
		}
		set
		{
			if (JobType != ContentDeploymentJobType.RemoteImport)
			{
				throw new InvalidOperationException();
			}
			jobItem["RemoteEnableEventReceivers"] = Store.GetWssBooleanFieldValueFromBoolean(value);
		}
	}

	internal bool RemoteFileCompression
	{
		get
		{
			if (JobType != ContentDeploymentJobType.RemoteImport)
			{
				throw new InvalidOperationException();
			}
			bool result = defaultRemoteFileCompression;
			if (jobItem.Properties.ContainsKey(propertyRemoteFileCompression))
			{
				string value = (string)jobItem.Properties[propertyRemoteFileCompression];
				result = bool.Parse(value);
			}
			return result;
		}
		set
		{
			if (JobType != ContentDeploymentJobType.RemoteImport)
			{
				throw new InvalidOperationException();
			}
			jobItem.Properties[propertyRemoteFileCompression] = value.ToString(CultureInfo.InvariantCulture);
		}
	}

	internal Guid RemoteSourceJobId
	{
		get
		{
			if (JobType != ContentDeploymentJobType.RemoteImport)
			{
				throw new InvalidOperationException();
			}
			return CommonUtilities.GetGuidProperty(jobItem.Properties, propertyRemoteSourceJobId, Guid.Empty);
		}
		set
		{
			if (JobType != ContentDeploymentJobType.RemoteImport)
			{
				throw new InvalidOperationException();
			}
			CommonUtilities.SetGuidProperty(jobItem.Properties, propertyRemoteSourceJobId, value);
		}
	}

	/// <summary>Gets the location of the data files that have been exported.</summary>
	/// <returns>The location of the exported data files.</returns>
	public string FileLocation
	{
		get
		{
			string result = null;
			if (JobType == ContentDeploymentJobType.ServerToServer)
			{
				if (exportSettings != null)
				{
					result = exportSettings.FileLocation;
				}
			}
			else if (JobType == ContentDeploymentJobType.RemoteImport && importSettingsBeingUsed != null)
			{
				result = importSettingsBeingUsed.FileLocation;
			}
			return result;
		}
	}

	/// <summary>Indicates that the export is about to start. </summary>
	public event ContentDeploymentEventHandler Exporting;

	/// <summary>Specifies the event that is raised when the data transfer is about to start.</summary>
	public event ContentDeploymentEventHandler Transferring;

	/// <summary>Indicates that the import is about to start.</summary>
	public event ContentDeploymentEventHandler Importing;

	internal override void Initialize(SPListItem jobItem)
	{
		Initialize(jobItem, isNewlyCreated: false);
	}

	internal override void Initialize(SPListItem jobItem, bool isNewlyCreated)
	{
		ULS.SendTraceTag(828860005u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.Initialize(): Begin.");
		this.jobItem = jobItem;
		this.isNewlyCreated = isNewlyCreated;
		if (this.isNewlyCreated)
		{
			ULS.SendTraceTag(895841655u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.Initialize(): Initializing a newly created job.");
			Id = Guid.NewGuid();
			PathId = Guid.Empty;
			JobType = ContentDeploymentJobType.ServerToServer;
			LastRunTime = DateTime.MinValue;
			LastStatus = ContentDeploymentJobStatus.NotAvailable;
			LastStatusMessage = Resources.GetString("CDJobStatusNeverRun");
			IsEnabled = false;
			IsQuickDeployJob = false;
			ExportMethod = SPExportMethodType.ExportAll;
		}
		ULS.SendTraceTag(828860007u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.Initialize(): End. Id = {0}", Id);
	}

	private void RefetchListItem()
	{
		RefetchListItemOnly();
		timerJob = null;
		if (path != null)
		{
			if (path.QuickDeployJob != null)
			{
				Path.QuickDeployJob.Dispose();
			}
			path.Dispose();
			path = null;
		}
		if (jobReport != null)
		{
			jobReport.Dispose();
			jobReport = null;
		}
	}

	private void RefetchListItemOnly()
	{
		Guid id = Id;
		SPListItem jobListItem = GetJobListItem(ListItem.Web, id);
		jobItem = jobListItem;
	}

	private ContentDeploymentJobReport GetJobsReportForProgressUpdate()
	{
		RefetchListItemOnly();
		return GetJobsReport();
	}

	private ContentDeploymentJobReport GetJobsReport()
	{
		ContentDeploymentJobReport instance = ContentDeploymentJobReport.GetInstance(LastReportId);
		instance.ReportHelper = reportHelper;
		return instance;
	}

	private ContentDeploymentJobDefinition CreateTimerJob(string timerJobDefinitionName, SPSchedule schedule, bool isRunNowJob)
	{
		ContentDeploymentConfiguration instance = ContentDeploymentConfiguration.GetInstance();
		SPServer sPServer = null;
		switch (JobType)
		{
		case ContentDeploymentJobType.ServerToServer:
			sPServer = instance.ExportSPServer;
			break;
		case ContentDeploymentJobType.RemoteImport:
			sPServer = instance.ImportSPServer;
			break;
		default:
			ULS.SendTraceWithCallStackTag(876115052u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Unexpected, "ContentDeploymentJob.CreateTimerJob(): TimerJobName = '{0}', Unknown Job Type (={1}) error", timerJobDefinitionName, JobType);
			throw new SPException(Resources.GetFormattedString("CDInvalidJobType", JobType));
		}
		ContentDeploymentJobDefinition contentDeploymentJobDefinition = new ContentDeploymentJobDefinition(timerJobDefinitionName, Store.GetAdminWssService(), sPServer, SPJobLockType.Job);
		contentDeploymentJobDefinition.JobId = Id;
		contentDeploymentJobDefinition.Schedule = schedule;
		contentDeploymentJobDefinition.IsDisabled = !IsEnabled;
		contentDeploymentJobDefinition.DeleteJobOnFailure = isRunNowJob;
		SPJobDefinitionCollection jobDefinitions = GetJobDefinitions();
		jobDefinitions.Add(contentDeploymentJobDefinition);
		return contentDeploymentJobDefinition;
	}

	private void EnsureLastReport()
	{
		RefetchListItem();
		if (LastReportId.Equals(Guid.Empty) || (LastReport.Status != ContentDeploymentJobStatus.Preparing && LastReport.Status != ContentDeploymentJobStatus.ImportPreparing))
		{
			ContentDeploymentJobReport contentDeploymentJobReport = ContentDeploymentJobReport.CreateNew(Id);
			contentDeploymentJobReport.Update();
			LastReport = contentDeploymentJobReport;
		}
		LastReportId = LastReport.ListItem.UniqueId;
		UpdateJobListItem();
	}

	internal void EnsureTimerJob()
	{
		string timerJobName = GetTimerJobName();
		SPSchedule schedule = SPSchedule.FromString("yearly at Dec 31 01:00:00");
		SPJobDefinitionCollection jobDefinitions = GetJobDefinitions();
		ContentDeploymentJobDefinition value = jobDefinitions.GetValue<ContentDeploymentJobDefinition>(timerJobName);
		if (value != null)
		{
			ULS.SendTraceTag(1647605350u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.EnsureTimerJob(): CDJobName='{0}'. Found a lingering timer job with the name {1}. Deleting.", Name, timerJobName);
			value.Delete();
		}
		ContentDeploymentJobDefinition contentDeploymentJobDefinition = CreateTimerJob(timerJobName, schedule, isRunNowJob: false);
		TimerJobDefinitionId = contentDeploymentJobDefinition.Id;
		TimerJobDefinition = contentDeploymentJobDefinition;
	}

	internal void EnsureOneTimeTimerJob()
	{
		string timerJobName = GetTimerJobName();
		DateTime dt = new DateTime(2000, 1, 1, 3, 0, 0);
		SPSchedule schedule = new SPOneTimeSchedule(dt);
		ContentDeploymentJobDefinition contentDeploymentJobDefinition = CreateTimerJob(timerJobName, schedule, isRunNowJob: false);
		TimerJobDefinitionId = contentDeploymentJobDefinition.Id;
		TimerJobDefinition = contentDeploymentJobDefinition;
	}

	private string GetTimerJobName()
	{
		string text = string.Format(CultureInfo.InvariantCulture, "ContentDeploymentJobDefinition: {0}", new object[1] { Name });
		if (text.Length > 128)
		{
			text = string.Format(CultureInfo.InvariantCulture, "ContentDeploymentJobDefinition: {0}", new object[1] { Id });
		}
		return text;
	}

	internal static string GetRemoteImportJobsName(Guid sourceId)
	{
		return Resources.GetFormattedString("CDRemoteImportJobName", sourceId);
	}

	internal void RecreateTimerJob(SPServer timerJobServer)
	{
		if (!(TimerJobDefinitionId == Guid.Empty))
		{
			ContentDeploymentJobDefinition contentDeploymentJobDefinition = (ContentDeploymentJobDefinition)TimerJobDefinition;
			ContentDeploymentJobDefinition contentDeploymentJobDefinition2 = new ContentDeploymentJobDefinition(contentDeploymentJobDefinition.Name, contentDeploymentJobDefinition.Service, timerJobServer, SPJobLockType.Job);
			contentDeploymentJobDefinition2.JobId = contentDeploymentJobDefinition.JobId;
			contentDeploymentJobDefinition2.Schedule = contentDeploymentJobDefinition.Schedule;
			contentDeploymentJobDefinition2.IsDisabled = contentDeploymentJobDefinition.IsDisabled;
			contentDeploymentJobDefinition2.DeleteJobOnFailure = contentDeploymentJobDefinition.DeleteJobOnFailure;
			contentDeploymentJobDefinition2.Retry = contentDeploymentJobDefinition.Retry;
			ContentDeploymentJobOverrideSettings jobOverrideSettings = contentDeploymentJobDefinition.GetJobOverrideSettings();
			contentDeploymentJobDefinition2.SetJobOverrideSettings(jobOverrideSettings);
			SPJobDefinitionCollection jobDefinitions = GetJobDefinitions();
			jobDefinitions[contentDeploymentJobDefinition.Id].Delete();
			jobDefinitions.Add(contentDeploymentJobDefinition2);
			contentDeploymentJobDefinition2.Update();
			TimerJobDefinitionId = contentDeploymentJobDefinition2.Id;
			TimerJobDefinition = contentDeploymentJobDefinition2;
			UpdateJobListItem();
			RefetchListItem();
		}
	}

	internal ContentDeploymentJob(ContentDeploymentJobCollection inParentCollection)
	{
		parentCollection = inParentCollection;
		isNewlyCreated = true;
	}

	internal ContentDeploymentJob(SPListItem jobItem, ContentDeploymentJobCollection inParentCollection)
	{
		parentCollection = inParentCollection;
		Initialize(jobItem, isNewlyCreated: false);
	}

	private ContentDeploymentJob(SPListItem jobItem, bool isNewlyCreated)
	{
		Initialize(jobItem, isNewlyCreated);
	}

	private static SPJobDefinitionCollection GetJobDefinitions()
	{
		return Store.GetAdminWssService().JobDefinitions;
	}

	private void ValidateJobName(string jobName)
	{
		CommonUtilities.ConfirmNotNull(jobName, "Name");
		SPQuery camlQuery = CamlHelper.GetCamlQuery(CamlQueryHelper.OperationType.Eq, "Name", SPFieldType.Text, jobName);
		camlQuery.RowLimit = 2u;
		SPListItemCollection items = jobItem.ParentList.GetItems(camlQuery);
		if ((isNewlyCreated && items.Count >= 1) || (!isNewlyCreated && items.Count > 1))
		{
			ULS.SendTraceWithCallStackTag(895841656u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.ValidateJobName(): Duplicate Job name: {0}", jobName);
			throw new ArgumentException(Resources.GetString("CDErrorDuplicateCDJobName"));
		}
	}

	private void ValidateStatusIsNotNewlyCreated(string operationName)
	{
		if (isNewlyCreated)
		{
			ULS.SendTraceWithCallStackTag(1664692786u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.ValidateStatusIsNotNewlyCreated() : JobName='{0}', job is newly created.", Name);
			throw new InvalidOperationException(Resources.GetFormattedString("CDErrorInvalidCDJobStateNewlyCreated", operationName));
		}
	}

	internal bool IsFullSiteDeploymentJob()
	{
		if (JobType == ContentDeploymentJobType.ServerToServer)
		{
			if (ExportObjects == null || ExportObjects.Count == 0)
			{
				return true;
			}
			if (ExportObjects.Count == 1 && ExportObjects[0].Type == SPDeploymentObjectType.Site && ExportObjects[0].IncludeDescendants == SPIncludeDescendants.All)
			{
				return true;
			}
		}
		return false;
	}

	private void Validate()
	{
		ValidateJobName(Name);
		if (JobType == ContentDeploymentJobType.ServerToServer && !IsQuickDeployJob)
		{
			if (PathId.Equals(Guid.Empty))
			{
				ULS.SendTraceWithCallStackTag(1664692787u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.Validate(): JobName='{0}'. PathId is not set.", Name);
				throw new ArgumentException(Resources.GetString("ErrorPathForCDJobMustBeSet"));
			}
			using ContentDeploymentPath contentDeploymentPath = ContentDeploymentPath.GetInstance(PathId);
			if (contentDeploymentPath == null)
			{
				ULS.SendTraceWithCallStackTag(1664692788u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.Validate(): JobName='{0}'. Path is not found.", Name);
				throw new ArgumentException(Resources.GetString("ErrorPathForCDJobMustBeSet"));
			}
		}
		if (NotificationSettings != ContentDeploymentNotificationSettings.None)
		{
			if (string.IsNullOrEmpty(NotificationEmailAddresses))
			{
				ULS.SendTraceWithCallStackTag(1664692789u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.Validate(): JobName='{0}'. Error notification e-mail is not set.", Name);
				throw new ArgumentException(Resources.GetString("ErrorNotificationEmailsForCDJobMustBeSet"));
			}
			CommonUtilities.ValidateEmailAddresses(NotificationEmailAddresses);
		}
		if (JobType == ContentDeploymentJobType.ServerToServer && (ExportObjects == null || ExportObjects.Count == 0))
		{
			using (SPSite sPSite = new SPSite(Path.SourceSiteUrl))
			{
				SPExportObject sPExportObject = new SPExportObject();
				sPExportObject.Type = SPDeploymentObjectType.Site;
				sPExportObject.Id = sPSite.ID;
				sPExportObject.IncludeDescendants = SPIncludeDescendants.All;
				sPExportObject.Url = "/";
				ExportObjects.Add(sPExportObject);
			}
		}
	}

	private void OnExporting()
	{
		if (this.Exporting != null)
		{
			this.Exporting(this, new ContentDeploymentEventArgs(this));
		}
	}

	private void OnTransferring()
	{
		if (this.Transferring != null)
		{
			this.Transferring(this, new ContentDeploymentEventArgs(this));
		}
	}

	private void OnImporting()
	{
		if (this.Importing != null)
		{
			this.Importing(this, new ContentDeploymentEventArgs(this));
		}
	}

	internal static Collection<Guid> GetEnabledQuickDeployJobsForSite(SPSite site)
	{
		ULS.SendTraceTag(930036082u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.GetEnabledQuickDeployJobsForSite(): Begin. Site='{0}'", (site == null) ? "NULL" : site.Url);
		Collection<Guid> collection = null;
		string text = null;
		try
		{
			text = site.RootWeb.Properties["QuickDeployJobs"];
		}
		catch (ArgumentException ex)
		{
			ULS.SendTraceWithCallStackTag(1664692790u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.GetEnabledQuickDeployJobsForSite(): caught exception:'{0}'.", ex.ToString());
		}
		collection = ((!string.IsNullOrEmpty(text)) ? CommonUtilities.DeserializeObjectFromXml<Collection<Guid>>(text) : new Collection<Guid>());
		ULS.SendTraceTag(930036083u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.GetEnabledQuickDeployJobsForSite(): End");
		return collection;
	}

	private static void SaveEnabledQuickDeployJobsForSite(SPSite site, Collection<Guid> quickDeployJobs)
	{
		ULS.SendTraceTag(930036084u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.SaveEnabledQuickDeployJobsForSite(): Begin. Site='{0}'", (site == null) ? "NULL" : site.Url);
		string value = CommonUtilities.SerializeObjectToXml(quickDeployJobs);
		site.RootWeb.Properties["QuickDeployJobs"] = value;
		site.RootWeb.Properties.Update();
		ULS.SendTraceTag(930036085u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.SaveEnabledQuickDeployJobsForSite(): End");
	}

	internal static void AddEnabledQuickDeployJobToSite(SPSite site, Guid jobId)
	{
		ULS.SendTraceTag(930036086u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.AddEnabledQuickDeployJobToSite(): Begin. Site='{0}', jobId='{1}'.", (site == null) ? "NULL" : site.Url, jobId);
		Collection<Guid> enabledQuickDeployJobsForSite = GetEnabledQuickDeployJobsForSite(site);
		if (!enabledQuickDeployJobsForSite.Contains(jobId))
		{
			enabledQuickDeployJobsForSite.Add(jobId);
			SaveEnabledQuickDeployJobsForSite(site, enabledQuickDeployJobsForSite);
		}
		ULS.SendTraceTag(930036087u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.AddEnabledQuickDeployJobToSite(): End");
	}

	internal static void DeleteDisabledQuickDeployJobFromSite(SPSite site, Guid jobId)
	{
		ULS.SendTraceTag(930036088u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.DeleteDisabledQuickDeployJobFromSite(): Begin. Site='{0}', jobId='{1}'.", (site == null) ? "NULL" : site.Url, jobId);
		Collection<Guid> enabledQuickDeployJobsForSite = GetEnabledQuickDeployJobsForSite(site);
		if (enabledQuickDeployJobsForSite.Contains(jobId))
		{
			enabledQuickDeployJobsForSite.Remove(jobId);
			SaveEnabledQuickDeployJobsForSite(site, enabledQuickDeployJobsForSite);
		}
		ULS.SendTraceTag(930036089u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.DeleteDisabledQuickDeployJobFromSite(): End");
	}

	/// <summary>Adds this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object to the list of Quick Deploy items in the given <see cref="T:Microsoft.SharePoint.SPWeb" /> object.</summary>
	/// <param name="web">The <see cref="T:Microsoft.SharePoint.SPWeb" /> object in which the QuickDeployItems list resides.</param>
	/// <param name="itemType">The <see cref="T:Microsoft.SharePoint.Deployment.SPDeploymentObject" /> type.</param>
	/// <param name="itemUrl">The URL of the object to deploy.</param>
	public static void AddQuickDeployObject(SPWeb web, SPDeploymentObjectType itemType, string itemUrl)
	{
		ULS.SendTraceWithCallStackTag(895841658u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.AddQuickDeployObject(): Begin. Web='{0}', itemType='{1}', itemUrl='{2}'.", (web == null) ? "NULL" : web.Url, itemType, itemUrl);
		SPWeb sPWeb = null;
		sPWeb = Store.GetRootWeb(web);
		Collection<Guid> enabledQuickDeployJobsForSite = GetEnabledQuickDeployJobsForSite(sPWeb.Site);
		if (enabledQuickDeployJobsForSite.Count == 0)
		{
			ULS.SendTraceWithCallStackTag(1664692791u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.AddQuickDeployObject(): Did not find quick deploy jobs for site. Site = '{0}'.", (sPWeb.Site == null) ? "NULL" : sPWeb.Site.Url);
			throw new ContentDeploymentException(Resources.GetFormattedString("ErrorQuickDeployJobsNotConfiguredForSite", sPWeb.Url));
		}
		SPList quickDeployItemsList = QuickDeploy.GetQuickDeployItemsList(sPWeb);
		foreach (Guid item in enabledQuickDeployJobsForSite)
		{
			SPListItem sPListItem = quickDeployItemsList.AddItem();
			sPListItem["Title"] = item.ToString();
			sPListItem["JobId"] = item.ToString();
			sPListItem["ItemType"] = (int)itemType;
			sPListItem["ItemUrl"] = itemUrl;
			sPListItem.Update();
		}
		ULS.SendTraceTag(895841840u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.AddQuickDeployObject(): End");
	}

	private void GetQuickDeployObjects()
	{
		using SPSite sPSite = new SPSite(Path.SourceSiteUrl);
		SPList quickDeployItemsList = QuickDeploy.GetQuickDeployItemsList(sPSite.RootWeb);
		SPQuery camlQuery = CamlHelper.GetCamlQuery(CamlQueryHelper.OperationType.Eq, "JobId", SPFieldType.Guid, Id.ToString(), CamlHelper.BuiltInOrderBy.NVPField);
		camlQuery.RowLimit = 2000u;
		SPExportObjectCollection exportObjects = exportSettings.ExportObjects;
		if (exportObjects.Count > 0)
		{
			exportObjects.Clear();
		}
		ContentIterator contentIterator = new ContentIterator();
		contentIterator.ProcessListItems(quickDeployItemsList, camlQuery, delegate(SPListItem listItem)
		{
			SPExportObject exportObj = new SPExportObject
			{
				Url = new SPFieldUrlValue(listItem["ItemUrl"].ToString()).Description,
				Type = (SPDeploymentObjectType)int.Parse(listItem["ItemType"].ToString(), NumberStyles.Number, CultureInfo.InvariantCulture),
				ExcludeChildren = false
			};
			exportObjects.Add(exportObj);
		}, delegate(SPListItem listItem, Exception e)
		{
			ULS.SendTraceWithCallStackTag(1664692792u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.GetQuickDeployObjects(): Caught exception: '{0}'", (e == null) ? "NULL" : e.ToString());
			return true;
		});
	}

	private bool HasQuickDeployObjects()
	{
		if (Path == null)
		{
			return false;
		}
		bool hasQuickDeployObjects = false;
		ContentDeploymentJobUtils.RetryWithElevatedPrivileges(delegate
		{
			using SPSite sPSite = new SPSite(Path.SourceSiteUrl);
			SPList quickDeployItemsList = QuickDeploy.GetQuickDeployItemsList(sPSite.RootWeb);
			SPQuery camlQuery = CamlHelper.GetCamlQuery(CamlQueryHelper.OperationType.Eq, "JobId", SPFieldType.Guid, Id.ToString(), CamlHelper.BuiltInOrderBy.NVPField);
			camlQuery.RowLimit = 1u;
			hasQuickDeployObjects = quickDeployItemsList != null && quickDeployItemsList.GetItems(camlQuery).Count > 0;
		});
		return hasQuickDeployObjects;
	}

	private void ClearQuickDeployObjects()
	{
		using SPSite sPSite = new SPSite(Path.SourceSiteUrl);
		SPWeb rootWeb = sPSite.RootWeb;
		CmsSecurityUtilities.RunWithAllowUnsafeUpdates(rootWeb, delegate
		{
			SPList quickDeployItemsList = QuickDeploy.GetQuickDeployItemsList(rootWeb);
			SPQuery camlQuery = CamlHelper.GetCamlQuery(CamlQueryHelper.OperationType.Eq, "JobId", SPFieldType.Guid, Id.ToString(), CamlHelper.BuiltInOrderBy.NVPField);
			camlQuery.RowLimit = 2000u;
			SPExportObjectCollection exportObjects = exportSettings.ExportObjects;
			ContentIterator contentIterator = new ContentIterator();
			contentIterator.ProcessListItems(quickDeployItemsList, camlQuery, fIterateInReverseOrder: true, delegate(SPListItem listItem)
			{
				foreach (SPExportObject item in exportObjects)
				{
					string description = new SPFieldUrlValue(listItem["ItemUrl"].ToString()).Description;
					if (!string.IsNullOrEmpty(item.Url) && item.Url.Equals(description))
					{
						listItem.Delete();
						break;
					}
				}
			}, delegate(SPListItem listItem, Exception e)
			{
				ULS.SendTraceWithCallStackTag(1664692793u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.ClearQuickDeployObjects(): Caught exception: '{0}'", (e == null) ? "NULL" : e.ToString());
				return true;
			});
			exportObjects.Clear();
		});
	}

	private void RemoveQuickDeployObject(SPExportObject exportObject)
	{
		if (string.IsNullOrEmpty(exportObject.Url))
		{
			return;
		}
		using SPSite sPSite = new SPSite(Path.SourceSiteUrl);
		SPWeb rootWeb = sPSite.RootWeb;
		CmsSecurityUtilities.RunWithAllowUnsafeUpdates(rootWeb, delegate
		{
			SPList quickDeployItemsList = QuickDeploy.GetQuickDeployItemsList(rootWeb);
			SPQuery camlQuery = CamlHelper.GetCamlQuery(CamlQueryHelper.OperationType.Eq, "JobId", SPFieldType.Guid, Id.ToString(), CamlHelper.BuiltInOrderBy.NVPField);
			camlQuery.RowLimit = 2000u;
			ContentIterator ci = new ContentIterator();
			ci.ProcessListItems(quickDeployItemsList, camlQuery, fIterateInReverseOrder: true, delegate(SPListItem listItem)
			{
				string description = new SPFieldUrlValue(listItem["ItemUrl"].ToString()).Description;
				if (exportObject.Url.Equals(description))
				{
					listItem.Delete();
					ci.Cancel = true;
				}
			}, delegate(SPListItem listItem, Exception e)
			{
				ULS.SendTraceWithCallStackTag(1664692833u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.RemoveQuickDeployObject(): Caught exception: '{0}'", (e == null) ? "NULL" : e.ToString());
				return true;
			});
		});
	}

	private static void RemoveAllQuickDeployInfoForJob(string siteUrl, Guid jobId)
	{
		try
		{
			ContentDeploymentJobUtils.RetryWithElevatedPrivileges(delegate
			{
				SPSite site = new SPSite(siteUrl);
				try
				{
					SPWeb rootWeb = site.RootWeb;
					CmsSecurityUtilities.RunWithAllowUnsafeUpdates(rootWeb, delegate
					{
						SPList quickDeployItemsList = QuickDeploy.GetQuickDeployItemsList(rootWeb);
						SPQuery camlQuery = CamlHelper.GetCamlQuery(CamlQueryHelper.OperationType.Eq, "JobId", SPFieldType.Guid, jobId.ToString(), CamlHelper.BuiltInOrderBy.NVPField);
						camlQuery.RowLimit = 2000u;
						ContentIterator contentIterator = new ContentIterator();
						contentIterator.ProcessListItems(quickDeployItemsList, camlQuery, fIterateInReverseOrder: true, delegate(SPListItem item)
						{
							item.Delete();
						}, delegate(SPListItem item, Exception e)
						{
							ULS.SendTraceWithCallStackTag(1664692834u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.RemoveAllQuickDeployInfoForJob(): Caught exception: '{0}'", (e == null) ? "NULL" : e.ToString());
							return true;
						});
						DeleteDisabledQuickDeployJobFromSite(site, jobId);
					});
				}
				finally
				{
					if (site != null)
					{
						((IDisposable)site).Dispose();
					}
				}
			});
		}
		catch (UnauthorizedAccessException ex)
		{
			ULS.SendTraceTag(1731292976u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.delete(): UnauthorizedAccessException trying to cleanup quick deploy info. Error will be ignored. Exception :'{0}'.", ex.ToString());
		}
	}

	internal static void GetExceptionInformationForJob(Exception ex, bool getDetails, out string exceptionMessage, out string description, out string recommendation)
	{
		GetExceptionInformationForJob(ex, getDetails, out exceptionMessage, out description, out recommendation, null);
	}

	internal static void GetExceptionInformationForJob(Exception ex, bool getDetails, out string exceptionMessage, out string description, out string recommendation, ContentDeploymentPath path)
	{
		exceptionMessage = string.Empty;
		description = string.Empty;
		recommendation = string.Empty;
		if (ex == null)
		{
			return;
		}
		WebException ex2 = ex as WebException;
		SoapException ex3 = ex as SoapException;
		if (ex2 != null)
		{
			HttpWebResponse httpWebResponse = ex2.Response as HttpWebResponse;
			if (ex2.Status == WebExceptionStatus.Timeout)
			{
				exceptionMessage = Resources.GetFormattedString("CDErrorTimoutErrorMessage", (path == null) ? string.Empty : path.DestinationAdminServerUri.ToString(), ex2.Message);
				description = exceptionMessage;
				recommendation = Resources.GetFormattedString("CDErrorTimeoutRecommendation");
			}
			else if (httpWebResponse != null && httpWebResponse.StatusCode == HttpStatusCode.Unauthorized)
			{
				exceptionMessage = Resources.GetFormattedString("CDErrorUnauthorizedWebRequestError", ex2.Message);
				description = exceptionMessage;
				string siteUrl = ((path == null) ? DeployPathPage.GetUrl() : DeployPathPage.GetUrl(path.Id));
				recommendation = Resources.GetFormattedString("CDErrorUnauthorizedWebRequestRecommendation", CommonUtilities.GetUrlDisplayLink(siteUrl, Resources.GetString("CDEditDeploymentPathPageTitle")));
			}
			else
			{
				exceptionMessage = Resources.GetFormattedString("CDErrorGenericWebResponseError");
			}
		}
		else if (ex3 != null)
		{
			if (getDetails && ex3.Detail != null && !string.IsNullOrEmpty(ex3.Detail.InnerXml))
			{
				exceptionMessage = Resources.GetFormattedString("CDErrorGenericWebServiceErrorWithDetails", ex3.Message, ex3.Detail.OuterXml);
			}
			else
			{
				exceptionMessage = Resources.GetFormattedString("CDErrorGenericWebServiceError", ex3.Message);
			}
		}
		else
		{
			exceptionMessage = Resources.GetFormattedString("CDErrorGenericExceptionMessage", ex.GetType().FullName, ex.Message);
		}
	}

	private void UpdateReportUseCompression(bool useCompression)
	{
		RefetchListItem();
		ContentDeploymentJobReport lastReport = LastReport;
		if (lastReport.UseCompression != useCompression)
		{
			lastReport.UseCompression = useCompression;
			lastReport.Update();
		}
	}

	private void UpdateReportContentSize(long size)
	{
		RefetchListItem();
		ContentDeploymentJobReport lastReport = LastReport;
		lastReport.ContentSize = size;
		lastReport.Update();
	}

	private void UpdateReportWithExportLogInfo(string logFilePath)
	{
		ContentDeploymentJobUtils.TryCreateCompressedLogFile(ref logFilePath);
		ULS.SendTraceTag(1664692835u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "Content Deployment Export log for job {0} located at '{1};{2}'.", Name, Environment.MachineName, logFilePath);
		RefetchListItem();
		LastReport.ExportLogServerName = Environment.MachineName;
		LastReport.ExportLogFileLocation = logFilePath;
		LastReport.Update();
	}

	private void UpdateReportWithImportLogInfo(string logFilePath)
	{
		if (JobType != ContentDeploymentJobType.RemoteImport)
		{
			throw new InvalidOperationException();
		}
		ContentDeploymentJobUtils.TryCreateCompressedLogFile(ref logFilePath);
		ULS.SendTraceTag(1664692836u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "Content Deployment Import log for job {0} located at '{1};{2}'.", Name, Environment.MachineName, logFilePath);
		RefetchListItem();
		LastReport.ImportLogServerName = Environment.MachineName;
		LastReport.ImportLogFileLocation = logFilePath;
		LastReport.Update();
	}

	private void CleanupExportLogsIfNeeded()
	{
		ContentDeploymentJobUtils.CleanupOldFiles(GetPathForJobsPrimeLogs(Id), string.Format(CultureInfo.InvariantCulture, "ExportLog_{0}.{1}", new object[2] { "*", "*" }), Math.Max(0u, checked(ContentDeploymentConfiguration.GetInstance().DefaultReportsPerJob - 1)));
	}

	private void CleanupImportLogsIfNeeded()
	{
		ContentDeploymentJobUtils.CleanupOldFiles(GetPathForJobsPrimeLogs(RemoteSourceJobId), string.Format(CultureInfo.InvariantCulture, "ImportLog_{0}.{1}", new object[2] { "*", "*" }), Math.Max(0u, checked(ContentDeploymentConfiguration.GetInstance().DefaultReportsPerJob - 1)));
	}

	private void UpdateReportWithRemoteImportJobName()
	{
		RefetchListItem();
		ContentDeploymentJobReport lastReport = LastReport;
		lastReport.AddReportMessage(CreateJobProgressReportMessage(Resources.GetFormattedString("CDJobCreatedRemoteImportJob", GetRemoteImportJobsName(Id))));
		lastReport.Update();
	}

	private void UpdateLastImportStatus(ContentDeploymentRemoteJobStatus remoteJobStatus, bool setEndTime, bool setStatusMsg)
	{
		UpdateLastImportStatus(remoteJobStatus, setEndTime, setStatusMsg, null);
	}

	private void UpdateLastImportStatus(ContentDeploymentRemoteJobStatus remoteJobStatus, bool setEndTime, bool setStatusMsg, ReportMessage message)
	{
		RefetchListItem();
		if (setStatusMsg)
		{
			if (IsJobRunning(remoteJobStatus.Status) || remoteJobStatus.Status == ContentDeploymentJobStatus.Success)
			{
				LastStatus = remoteJobStatus.Status;
			}
			else
			{
				LastStatus = ContentDeploymentJobStatus.Failure;
			}
			LastStatusMessage = DeployUtilities.GetJobStatusMessageFromStatusCode(LastStatus, Name);
		}
		else
		{
			LastStatus = remoteJobStatus.Status;
		}
		UpdateJobListItem();
		ContentDeploymentJobReport lastReport = LastReport;
		lastReport.ImportedObjectCount = remoteJobStatus.ImportedObjectCount;
		if (setEndTime)
		{
			lastReport.EndTime = remoteJobStatus.EndTime;
		}
		if (setStatusMsg)
		{
			lastReport.Status = LastStatus;
			lastReport.StatusMessage = LastStatusMessage;
		}
		lastReport.ImportLogFileLocation = remoteJobStatus.ImportLogFilePath;
		lastReport.ImportLogServerName = remoteJobStatus.ImportLogFileMachineName;
		MergeRemoteStatusMessages(lastReport, remoteJobStatus);
		if (message != null)
		{
			lastReport.AddReportMessage(message);
		}
		lastReport.Update();
	}

	private void UpdateLastStatus(ContentDeploymentJobStatus status, JobItemUpdateMethod jobItemUpdateCallBack)
	{
		UpdateLastStatus(status, DateTime.MinValue, DateTime.MinValue, jobItemUpdateCallBack, null, null);
	}

	private void UpdateLastStatus(ContentDeploymentJobStatus status, JobItemUpdateMethod jobItemUpdateCallBack, ContentDeploymentRemoteJobStatus remoteJobStatus, ReportMessage message)
	{
		UpdateLastStatus(status, DateTime.MinValue, DateTime.MinValue, jobItemUpdateCallBack, remoteJobStatus, message);
	}

	private void UpdateLastStatus(ContentDeploymentJobStatus lastStatus, ReportMessage message)
	{
		UpdateLastStatus(lastStatus, DateTime.MinValue, DateTime.MinValue, null, null, message);
	}

	private void UpdateLastStatus(ContentDeploymentJobStatus lastStatus)
	{
		UpdateLastStatus(lastStatus, DateTime.MinValue, DateTime.MinValue, null, null, null);
	}

	private void UpdateLastStatus(ContentDeploymentJobStatus lastStatus, Exception ex)
	{
		UpdateLastStatus(lastStatus, ex, null);
	}

	private void UpdateLastStatus(ContentDeploymentJobStatus lastStatus, Exception ex, JobItemUpdateMethod jobItemUpdateCallback)
	{
		ReportMessage message = null;
		if (ex != null && lastStatus == ContentDeploymentJobStatus.Failure)
		{
			GetExceptionInformationForJob(ex, getDetails: true, out var exceptionMessage, out var description, out var recommendation, Path);
			string title = LastStatusMessage + exceptionMessage;
			message = new ReportMessage(title, MessageSeverity.Error, LastStatus.ToString(), description, recommendation, null);
		}
		UpdateLastStatus(lastStatus, DateTime.MinValue, DateTime.MinValue, jobItemUpdateCallback, null, message);
	}

	private void UpdateLastStatus(ContentDeploymentJobStatus lastStatus, DateTime startTime, DateTime endTime, ReportMessage message)
	{
		UpdateLastStatus(lastStatus, startTime, endTime, null, null, message);
	}

	private void UpdateLastStatus(ContentDeploymentJobStatus lastStatus, DateTime startTime, DateTime endTime, JobItemUpdateMethod jobItemCallBack, ContentDeploymentRemoteJobStatus remoteJobStatus, ReportMessage message)
	{
		UpdateLastStatus(lastStatus, startTime, endTime, jobItemCallBack, remoteJobStatus, message, checkCancel: false);
	}

	private bool UpdateLastStatusCheckCancel(ContentDeploymentJobStatus lastStatus, ReportMessage message)
	{
		return UpdateLastStatus(lastStatus, DateTime.MinValue, DateTime.MinValue, null, null, message, checkCancel: true);
	}

	private bool UpdateLastStatus(ContentDeploymentJobStatus lastStatus, DateTime startTime, DateTime endTime, JobItemUpdateMethod jobItemCallBack, ContentDeploymentRemoteJobStatus remoteJobStatus, ReportMessage message, bool checkCancel)
	{
		if (endTime == DateTime.MinValue)
		{
			endTime = DateTime.UtcNow;
		}
		string jobStatusMessageFromStatusCode = DeployUtilities.GetJobStatusMessageFromStatusCode(lastStatus, Name);
		RefetchListItem();
		if (checkCancel && IsMarkedForCancel(LastStatus, Name))
		{
			return true;
		}
		LastStatus = lastStatus;
		LastStatusMessage = jobStatusMessageFromStatusCode;
		if (startTime != DateTime.MinValue)
		{
			LastRunTime = startTime;
			if (lastStatus == ContentDeploymentJobStatus.Success)
			{
				LastSuccessfulDeploymentTime = startTime;
			}
		}
		jobItemCallBack?.Invoke(this);
		UpdateJobListItem();
		LastReport.Status = LastStatus;
		if (startTime != DateTime.MinValue)
		{
			LastReport.StartTime = startTime;
		}
		LastReport.EndTime = endTime;
		LastReport.StatusMessage = LastStatusMessage;
		MergeRemoteStatusMessages(LastReport, remoteJobStatus);
		if (message != null)
		{
			LastReport.AddReportMessage(message);
		}
		LastReport.Update();
		return false;
	}

	private static void MergeRemoteStatusMessages(ContentDeploymentJobReport report, ContentDeploymentRemoteJobStatus remoteJobStatus)
	{
		if (report != null && remoteJobStatus != null && remoteJobStatus.ReportMessages != null)
		{
			Collection<ReportMessage> reportMessages = remoteJobStatus.ReportMessages;
			for (int i = report.NumberOfRemoteMessagesMerged; i < reportMessages.Count; i = checked(i + 1))
			{
				report.AddReportMessage(reportMessages[i]);
			}
			report.NumberOfRemoteMessagesMerged = reportMessages.Count;
		}
	}

	private void MarkJobAsCancelledIfNeeded(Guid timerJobId)
	{
		if (timerJobId != Guid.Empty && LastAsyncRunJobId == timerJobId)
		{
			MarkJobAsCancelled(timerJobId);
		}
	}

	private void MarkJobAsCancelled(Guid timerJobId)
	{
		MarkJobAsCancelled(timerJobId, null);
	}

	private void MarkJobAsCancelled(Guid timerJobId, ReportMessage message)
	{
		UpdateLastStatus(ContentDeploymentJobStatus.Cancelled, delegate(ContentDeploymentJob job)
		{
			job.LastRunTime = DateTime.UtcNow;
			if (timerJobId != Guid.Empty && job.LastAsyncRunJobId == timerJobId)
			{
				job.LastAsyncRunJobId = Guid.Empty;
			}
		}, null, message);
		RefetchListItem();
	}

	private string GetJobStartingMessageText(string timerJobName)
	{
		if (IsTestRun)
		{
			if (string.IsNullOrEmpty(timerJobName))
			{
				return Resources.GetFormattedString("CDJobTestStarting", Name);
			}
			return Resources.GetFormattedString("CDJobTestStartingTimerJobDefinition", Name, timerJobName);
		}
		if (string.IsNullOrEmpty(timerJobName))
		{
			return Resources.GetFormattedString("CDJobRunStarting", Name);
		}
		return Resources.GetFormattedString("CDJobRunStartingTimerJobDefinition", Name, timerJobName);
	}

	private static ReportMessage CreateJobProgressReportMessage(string message)
	{
		return new ReportMessage(message, MessageSeverity.Informational, string.Empty, message, null, null);
	}

	private ReportMessage CreateSqlSnapshotReportMessage(MessageSeverity severity, string title, string message)
	{
		string formattedString = Resources.GetFormattedString("CDReportSqlSnapshotRecommendation", CommonUtilities.GetUrlDisplayLink(DeployJobPage.GetUrl(Id), Resources.GetString("CDReportSqlSnapshotRecommendationHyperlinkText")));
		return new ReportMessage(title, severity, LastStatus.ToString(), message, formattedString, null);
	}

	private void UpdateSqlSnapshotStatus(ReportMessage message, string snapshotName, bool updateListItem)
	{
		RefetchListItem();
		if (updateListItem)
		{
			CreatedSnapshotName = snapshotName;
			UpdateJobListItem();
		}
		if (message != null)
		{
			ContentDeploymentJobReport lastReport = LastReport;
			lastReport.AddReportMessage(message);
			lastReport.Update();
		}
	}

	private void UpdateDeploymentTimes(SPExportSettings exportSettings, string lastChangeToken)
	{
		RefetchListItem();
		SPExportObjectCollection sPExportObjectCollection = exportSettings.ExportObjects;
		DeploymentStatusDictionary deploymentStatusDictionary = Path.DeploymentStatusDictionary;
		string text = null;
		text = ((lastChangeToken != null) ? lastChangeToken : exportSettings.CurrentChangeToken);
		if (sPExportObjectCollection == null || sPExportObjectCollection.Count == 0)
		{
			string text2 = "/";
			DeploymentStatus value;
			bool flag = deploymentStatusDictionary.TryGetValue(text2, out value);
			if (!flag)
			{
				value = new DeploymentStatus();
			}
			value.ObjectType = SPDeploymentObjectType.Site;
			value.Url = text2;
			value.LastExportChangeToken = text;
			value.IncludeDescendants = SPIncludeDescendants.All;
			if (!flag)
			{
				deploymentStatusDictionary.Add(value);
			}
		}
		else
		{
			foreach (SPExportObject item in sPExportObjectCollection)
			{
				if (item.Type != SPDeploymentObjectType.Web && item.Type != SPDeploymentObjectType.Site)
				{
					continue;
				}
				string key = item.Url.ToUpperInvariant();
				DeploymentStatus value2;
				bool flag2 = deploymentStatusDictionary.TryGetValue(key, out value2);
				if (!flag2)
				{
					value2 = new DeploymentStatus();
				}
				if (!flag2 || value2.IncludeDescendants <= item.IncludeDescendants)
				{
					value2.ObjectType = item.Type;
					value2.Id = item.Id;
					value2.Url = item.Url;
					value2.LastExportChangeToken = text;
					value2.IncludeDescendants = item.IncludeDescendants;
					if (!flag2)
					{
						deploymentStatusDictionary.Add(value2);
					}
				}
			}
		}
		Path.Update();
	}

	private bool IsJobMarkedForCancel()
	{
		ULS.SendTraceTag(1664692837u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.IsJobMarkedForCancel(): - JobName='{0}'.", Name);
		RefetchListItem();
		return IsMarkedForCancel(LastStatus, Name);
	}

	private static bool IsMarkedForCancel(ContentDeploymentJobStatus status, string jobName)
	{
		if (status != ContentDeploymentJobStatus.CancelInProgress)
		{
			return false;
		}
		ULS.SendTraceWithCallStackTag(846674298u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.IsMarkedForCancel(): Job named '{0}' was marked to be cancelled.", jobName);
		return true;
	}

	private void SendEmailNotification()
	{
		if (NotificationSettings == ContentDeploymentNotificationSettings.None)
		{
			return;
		}
		bool flag = false;
		if ((NotificationSettings & ContentDeploymentNotificationSettings.SendEmailOnFailure) != ContentDeploymentNotificationSettings.None && (LastStatus == ContentDeploymentJobStatus.Failure || LastStatus == ContentDeploymentJobStatus.TestFailure))
		{
			flag = true;
		}
		if ((NotificationSettings & ContentDeploymentNotificationSettings.SendEmailOnSuccess) != ContentDeploymentNotificationSettings.None && (LastStatus == ContentDeploymentJobStatus.Success || LastStatus == ContentDeploymentJobStatus.TestSuccess))
		{
			flag = true;
		}
		if (!flag)
		{
			return;
		}
		string text = CommonUtilities.MakeClickableHtmlLink(ListItem.Web, DeploymentReportPage.GetFullUrl(LastReportId));
		string formattedString;
		string formattedString2;
		if (LastStatus == ContentDeploymentJobStatus.Success)
		{
			formattedString = Resources.GetFormattedString("CDEmailNotificationSubjectSuccess", Name, LastRunTime.ToLocalTime());
			formattedString2 = Resources.GetFormattedString("CDEmailNotificationBodySuccess", Name, (Path == null) ? string.Empty : Path.Name, text);
		}
		else if (LastStatus == ContentDeploymentJobStatus.TestSuccess)
		{
			formattedString = Resources.GetFormattedString("CDEmailNotificationSubjectTestSuccess", Name, LastRunTime.ToLocalTime());
			formattedString2 = Resources.GetFormattedString("CDEmailNotificationBodySuccess", Name, (Path == null) ? string.Empty : Path.Name, text);
		}
		else if (LastStatus == ContentDeploymentJobStatus.Failure)
		{
			formattedString = Resources.GetFormattedString("CDEmailNotificationSubjectFailed", Name, LastRunTime.ToLocalTime());
			formattedString2 = Resources.GetFormattedString("CDEmailNotificationBodyFailed", Name, (Path == null) ? string.Empty : Path.Name, text);
		}
		else
		{
			if (LastStatus != ContentDeploymentJobStatus.TestFailure)
			{
				return;
			}
			formattedString = Resources.GetFormattedString("CDEmailNotificationSubjectTestFailed", Name, LastRunTime.ToLocalTime());
			formattedString2 = Resources.GetFormattedString("CDEmailNotificationBodyFailed", Name, (Path == null) ? string.Empty : Path.Name, text);
		}
		CommonUtilities.SendEmail(ListItem.Web, NotificationEmailAddresses, formattedString, formattedString2, "text/html");
	}

	private ContentDeploymentJobStatus DoImport()
	{
		ContentDeploymentJobStatus contentDeploymentJobStatus = ContentDeploymentJobStatus.Failure;
		try
		{
			ULS.SendTraceTag(828860022u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "Starting Import operation for Job '{0}'", Name);
			CmsSecurityUtilities.EnsureEvaluationNotExpired();
			UpdateLastStatus(ContentDeploymentJobStatus.ImportInProgress, CreateJobProgressReportMessage(Resources.GetString("CDJobBeginningImportPhase")));
			OnImporting();
			importSettingsBeingUsed = GetImportSettingsToUse();
			SPImport sPImport = (importObjectBeingUsed = new SPImport(importSettingsBeingUsed));
			sPImport.ObjectImported += import_ObjectImported;
			sPImport.ProgressUpdated += import_ProgressUpdated;
			savedCacheSetings = SiteCacheSettingsWriter.SaveCacheSettingsBeforeImport(importSettingsBeingUsed.SiteUrl);
			SiteCacheSettingsWriter.UpdateCacheSettingsDuringImport(importSettingsBeingUsed.SiteUrl, isImportInProgress: true);
			SPChangeToken currentChangeToken;
			using (SPSite sPSite = new SPSite(sPImport.Settings.SiteUrl))
			{
				using (VariationSettings variationSettings = VariationSettingsFactory.CreateVariationSettings(sPSite))
				{
					currentChangeToken = sPSite.CurrentChangeToken;
					destinationRootWebUrl = sPSite.RootWeb.ServerRelativeUrl;
					variationSettings.DisableAutoSpawnDuringDeployment(disable: true);
				}
				savedQuickDeployJobs = GetEnabledQuickDeployJobsForSite(sPSite);
			}
			destinationSiteUrl = sPImport.Settings.SiteUrl;
			CleanupImportLogsIfNeeded();
			try
			{
				using (new JobProgressUpdater(this, sPImport))
				{
					sPImport.Run();
				}
			}
			catch (Exception ex)
			{
				ULS.SendTraceWithCallStackTag(1664692838u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.DoImport(): Caught exception: '{0}'.", ex.ToString());
				throw;
			}
			finally
			{
				UpdateReportWithImportLogInfo(importSettingsBeingUsed.LogFilePath);
			}
			using (SPSite sPSite2 = new SPSite(sPImport.Settings.SiteUrl))
			{
				SPChangeToken currentChangeToken2 = sPSite2.CurrentChangeToken;
				ScheduledItem.EnableSchedulingOnDeployedItems(sPSite2, currentChangeToken, currentChangeToken2, LastStatus.ToString(), LastReport);
			}
			try
			{
				RemoveRecordsEventReceivers(destinationSiteUrl);
			}
			catch (Exception ex2)
			{
				ULS.SendTraceWithCallStackTag(1698118006u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.DoImport(): Caught exception after calling RemoveRecordsEventReceivers() : '{0}'.", ex2.ToString());
			}
			try
			{
				RemovePreservationProperties(destinationSiteUrl);
			}
			catch (Exception ex3)
			{
				ULS.SendTraceWithCallStackTag(124835u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.DoImport(): Caught exception after calling RemovePreservationProperties() : '{0}'.", ex3.ToString());
			}
			ULS.SendTraceTag(828860023u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.DoImport(): Completed Import operation for Job '{0}'", Name);
			contentDeploymentJobStatus = ContentDeploymentJobStatus.Success;
			UpdateLastStatus(contentDeploymentJobStatus, CreateJobProgressReportMessage(Resources.GetFormattedString("CDJobCompletedSuccessfully", Name)));
			ULS.SendTraceTag(1664692839u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.DoImport(): End. JobName='{0}'", Name);
			return contentDeploymentJobStatus;
		}
		catch (Exception ex4)
		{
			ULSEvent.eventCmsCDImportFailed_ss.Send(Name, ex4.ToString());
			ULS.SendTraceWithCallStackTag(1664692840u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.DoImport(): Caught exception: '{0}'.", ex4.ToString());
			throw;
		}
		finally
		{
			if (!string.IsNullOrEmpty(destinationSiteUrl))
			{
				using VariationSettings variationSettings2 = VariationSettingsFactory.CreateVariationSettings(destinationSiteUrl, elevatedSite: false);
				variationSettings2.DisableAutoSpawnDuringDeployment(disable: false);
			}
			if (importSettingsBeingUsed != null && !string.IsNullOrEmpty(importSettingsBeingUsed.SiteUrl))
			{
				SiteCacheSettingsWriter.UpdateCacheSettingsDuringImport(importSettingsBeingUsed.SiteUrl, isImportInProgress: false);
			}
		}
	}

	private static string GetUploadUrl(string adminPortUrl, Guid remoteJobId, string filename)
	{
		return string.Format(CultureInfo.InvariantCulture, "{0}/_admin/Content Deployment/DeploymentUpload.aspx?filename=\"{1}\"&remoteJobId=\"{2}\"", new object[3] { adminPortUrl, filename, remoteJobId });
	}

	private void DeleteTemporaryFiles()
	{
		DeleteTemporaryFiles(force: false);
	}

	private void DeleteTemporaryFiles(bool force)
	{
		try
		{
			string text = null;
			switch (JobType)
			{
			case ContentDeploymentJobType.ServerToServer:
				text = GetPathForLocalJob(Id);
				break;
			case ContentDeploymentJobType.RemoteImport:
				text = GetPathForRemoteJob(Id);
				break;
			default:
				ULS.SendTraceTag(876115056u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.DeleteTemporaryFiles(): DeleteTemporary files called on an unexpected job-type: '{0}'", JobType.ToString());
				return;
			}
			if (!string.IsNullOrEmpty(text))
			{
				bool flag = !force && JobType == ContentDeploymentJobType.ServerToServer && (Path.KeepTemporaryFiles == TemporaryFilesOption.Always || (Path.KeepTemporaryFiles == TemporaryFilesOption.Failure && LastStatus != ContentDeploymentJobStatus.Success));
				if (Directory.Exists(text) && !flag)
				{
					DeleteDirectoryAsProcessAccount(text);
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(895841841u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Monitorable, "ContentDeploymentJob.DeleteTemporaryFiles(): Failed to delete the temp files for Content Deployment job named '{0}'. Exception was: '{1}'", Name, ex.ToString());
			ULSEvent.eventCmsCDDeleteTempFilesFailed_ss.Send(Name, ex.ToString());
		}
	}

	private void DeletePrimeLogFiles()
	{
		if (JobType != ContentDeploymentJobType.ServerToServer)
		{
			return;
		}
		try
		{
			DeleteDirectoryAsProcessAccount(GetPathForJobsPrimeLogs(Id));
		}
		catch (Exception ex)
		{
			ULS.SendTraceWithCallStackTag(1664692841u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob::DeletePrimeLogFiles(): Job '{0}' - failed to delete local log folder. Exception:'{1}'.", Name, ex.ToString());
			throw;
		}
		finally
		{
			try
			{
				if (PathId != Guid.Empty)
				{
					using ContentDeploymentPath contentDeploymentPath = ContentDeploymentPath.GetInstance(PathId);
					string remoteAdminServerUrlToUse = contentDeploymentPath.GetRemoteAdminServerUrlToUse();
					using ContentDeploymentRemoteImportSoapClient contentDeploymentRemoteImportSoapClient = new ContentDeploymentRemoteImportSoapClient(remoteAdminServerUrlToUse);
					contentDeploymentRemoteImportSoapClient.Credentials = contentDeploymentPath.GetCredentialCache(remoteAdminServerUrlToUse);
					contentDeploymentRemoteImportSoapClient.PreAuthenticate = true;
					contentDeploymentRemoteImportSoapClient.DeleteImportLogs(Id);
				}
			}
			catch (Exception ex2)
			{
				ULS.SendTraceWithCallStackTag(1664692842u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob::DeletePrimeLogFiles(): Job '{0}' - failed to delete remote log folder. Exception:'{1}'.", Name, ex2.ToString());
				throw;
			}
		}
	}

	private bool UploadFilesToRemoteServer(Guid remoteJobId, string adminPortUrl)
	{
		ULS.SendTraceTag(829651509u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.UploadFilesToRemoteServer(): Transmitting data to remote server for Job '{0}'; remoteJobId={1}, adminPortUrl={2}", Name, remoteJobId, adminPortUrl);
		if (UpdateLastStatusCheckCancel(ContentDeploymentJobStatus.TransferInProgress, CreateJobProgressReportMessage(Resources.GetString("CDJobTransferringData"))))
		{
			return false;
		}
		OnTransferring();
		HttpDataTransfer httpDataTransfer = new HttpDataTransfer();
		httpDataTransfer.Credentials = Path.GetCredentialCache(adminPortUrl);
		ArrayList arrayList = null;
		if (exportSettings.FileCompression)
		{
			arrayList = exportSettings.DataFiles;
		}
		else
		{
			arrayList = new ArrayList();
			DirectoryInfo directoryInfo = new DirectoryInfo(exportSettings.FileLocation);
			if (directoryInfo.Exists)
			{
				FileInfo[] files = directoryInfo.GetFiles();
				foreach (FileInfo fileInfo in files)
				{
					arrayList.Add(fileInfo.Name);
				}
			}
		}
		if (arrayList != null && arrayList.Count > 0)
		{
			using CancelChecker cancelChecker = new CancelChecker(this);
			foreach (object item in arrayList)
			{
				string text = (string)item;
				string sourceFilePath = System.IO.Path.Combine(exportSettings.FileLocation, text);
				string uploadUrl = GetUploadUrl(adminPortUrl, remoteJobId, text);
				if (cancelChecker.IsJobMarkedForCancel())
				{
					return false;
				}
				httpDataTransfer.UploadFile(sourceFilePath, uploadUrl, out var _);
			}
		}
		else
		{
			ULS.SendTraceTag(963326306u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Unexpected, "ContentDeploymentJob.UploadFilesToRemoteServer(): No files to upload. JobName={0}.", Name);
		}
		ULS.SendTraceTag(829651510u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.UploadFilesToRemoteServer(): Completed transmitting data to remote server for Job '{0}'", Name);
		return true;
	}

	private ContentDeploymentRemoteJobStatus DoRemoteImportOperation(ContentDeploymentRemoteImportSoapClient remoteImportClient, Guid remoteJobId)
	{
		ULS.SendTraceTag(879846773u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.DoRemoteImportOperation(): Starting the remote import job for source-Job '{0}'", Name);
		OnImporting();
		remoteImportClient.RunJob(remoteJobId);
		int num = ContentDeploymentConfiguration.GetInstance().RemotePollingInterval;
		if (num <= 0)
		{
			num = 10;
		}
		int num2 = ContentDeploymentConfiguration.GetInstance().RemoteTimeout;
		if (num2 <= 0)
		{
			num2 = 600;
		}
		remoteImportClient.Timeout = 100000;
		DateTime utcNow = DateTime.UtcNow;
		DateTime utcNow2 = DateTime.UtcNow;
		DateTime dateTime = DateTime.MinValue.ToUniversalTime();
		ReportMessage reportMessage = null;
		bool flag = true;
		ContentDeploymentRemoteJobStatus contentDeploymentRemoteJobStatus = null;
		ContentDeploymentRemoteJobStatus contentDeploymentRemoteJobStatus2 = null;
		do
		{
			Thread.Sleep(checked(num * 1000));
			DateTime utcNow3 = DateTime.UtcNow;
			reportMessage = null;
			flag = false;
			try
			{
				contentDeploymentRemoteJobStatus2 = remoteImportClient.GetJobStatus(remoteJobId);
				flag = true;
			}
			catch (WebException ex)
			{
				ULS.SendTraceWithCallStackTag(1667391797u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.DoRemoteImportOperation(): caught Web exception :'{0}'; Status='{1}. Will be re-trying.", ex.ToString(), ex.Status);
			}
			catch (SoapException ex2)
			{
				ULS.SendTraceWithCallStackTag(1664692844u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.DoRemoteImportOperation(): caught Soap exception :'{0}'", ex2.ToString());
				if (utcNow3.AddMilliseconds(100000.0) < DateTime.Now)
				{
					throw;
				}
				ULS.SendTraceTag(1664692845u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.DoRemoteImportOperation(): remoteImportClient.GetJobStatus request timed out. Will be re-trying.");
			}
			catch (Exception ex3)
			{
				ULS.SendTraceWithCallStackTag(1702179435u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.DoRemoteImportOperation(): caught exception :'{0}'. Will re-throw.", ex3.ToString());
				throw;
			}
			if (flag)
			{
				utcNow2 = DateTime.UtcNow;
				ULS.SendTraceTag(1664692846u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.DoRemoteImportOperation(): Got remote job status:'{0}'.", (contentDeploymentRemoteJobStatus2 == null) ? "NULL" : contentDeploymentRemoteJobStatus2.Status.ToString());
				if (contentDeploymentRemoteJobStatus == null || contentDeploymentRemoteJobStatus2.LastModifiedTime > contentDeploymentRemoteJobStatus.LastModifiedTime)
				{
					utcNow = DateTime.UtcNow;
				}
				if (utcNow.AddSeconds(num2) < DateTime.UtcNow && dateTime.AddSeconds(num2) < DateTime.UtcNow)
				{
					dateTime = DateTime.UtcNow;
					reportMessage = new ReportMessage(Resources.GetString("CDImportTimeoutWarningTitle"), MessageSeverity.Warning, LastStatus.ToString(), Resources.GetFormattedString("CDImportTimeoutWarningDescription", num2), Resources.GetString("CDImportTimeoutWarningRecommendation"), null);
				}
				contentDeploymentRemoteJobStatus = contentDeploymentRemoteJobStatus2;
				UpdateLastImportStatus(contentDeploymentRemoteJobStatus, setEndTime: true, setStatusMsg: false, reportMessage);
			}
		}
		while ((contentDeploymentRemoteJobStatus == null || IsJobRunningOrPreparing(contentDeploymentRemoteJobStatus.Status)) && utcNow2.AddSeconds(num2) > DateTime.UtcNow);
		if (contentDeploymentRemoteJobStatus == null || IsJobRunningOrPreparing(contentDeploymentRemoteJobStatus.Status))
		{
			ULS.SendTraceTag(1664692847u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.High, "ContentDeploymentJob.DoRemoteImportOperation(): Detect remote import job's timeout. jobStatusUpdateTimeoutThreshold={0}.", num2);
			if (contentDeploymentRemoteJobStatus == null)
			{
				contentDeploymentRemoteJobStatus = new ContentDeploymentRemoteJobStatus();
			}
			contentDeploymentRemoteJobStatus.Status = ContentDeploymentJobStatus.ImportTimedOut;
			ULSEvent.eventCmsCDImportJobTimedOut_s.Send(Name);
		}
		ULS.SendTraceTag(879846774u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.DoRemoteImportOperation(): Completed Performing import operation on remote server for Job '{0}'. With status={1}.", Name, (contentDeploymentRemoteJobStatus == null) ? "NULL" : contentDeploymentRemoteJobStatus.Status.ToString());
		return contentDeploymentRemoteJobStatus;
	}

	private void FlushWebsFromRecycleBin()
	{
		using SPSite sPSite = new SPSite(Path.SourceSiteUrl);
		SPRecycleBinItemCollectionPosition sPRecycleBinItemCollectionPosition = SPRecycleBinItemCollectionPosition.FirstPage;
		bool flag = false;
		while (!flag)
		{
			SPRecycleBinQuery sPRecycleBinQuery = new SPRecycleBinQuery();
			List<Guid> list = new List<Guid>();
			sPRecycleBinQuery.ItemState = SPRecycleBinItemState.SecondStageRecycleBin;
			sPRecycleBinQuery.RowLimit = 200;
			sPRecycleBinQuery.ItemCollectionPosition = sPRecycleBinItemCollectionPosition;
			SPRecycleBinItemCollection recycleBinItems = sPSite.GetRecycleBinItems(sPRecycleBinQuery);
			sPRecycleBinItemCollectionPosition = recycleBinItems.ItemCollectionPosition;
			foreach (SPRecycleBinItem item in recycleBinItems)
			{
				if (item.ItemType == SPRecycleBinItemType.Web)
				{
					list.Add(item.ID);
					ULS.SendTraceTag(1107346u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.FlushWebsFromRecycleBin():  flushing web '{0}' from recycle bin before starting export", item.Title);
				}
			}
			if (list.Count > 0)
			{
				sPSite.RecycleBin.Delete(list.ToArray());
			}
			if (recycleBinItems.Count < sPRecycleBinQuery.RowLimit || sPRecycleBinItemCollectionPosition == null)
			{
				flag = true;
			}
		}
	}

	private ContentDeploymentJobStatus DoServerToServer()
	{
		ContentDeploymentRemoteImportSoapClient contentDeploymentRemoteImportSoapClient = null;
		Guid remoteJobId = Guid.Empty;
		try
		{
			ULS.SendTraceTag(828860208u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.DoServerToServer(): Starting ServerToServer operation for Job '{0}'", Name);
			CleanupSqlSnapshotIfNeeded(updateItem: true);
			ContentDeploymentJobStatus lastStatus = ContentDeploymentJobStatus.Preparing;
			if (UpdateLastStatusCheckCancel(lastStatus, null))
			{
				return ContentDeploymentJobStatus.Cancelled;
			}
			Path.CheckSourceStatusAndThrow();
			OnExporting();
			InitializeExportSettings();
			UpdateReportUseCompression(exportSettings.FileCompression);
			if (IsQuickDeployJob && exportSettings.ExportObjects.Count == 0)
			{
				ULS.SendTraceTag(879846775u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.DoServerToServer(): The quick-deploy job named '{0}' has no content to quick-deploy", Name);
				lastStatus = ContentDeploymentJobStatus.Success;
				UpdateLastStatus(lastStatus);
				return lastStatus;
			}
			lastStatus = ((!IsTestRun) ? ContentDeploymentJobStatus.ExportInProgress : ContentDeploymentJobStatus.TestExporting);
			if (UpdateLastStatusCheckCancel(lastStatus, CreateJobProgressReportMessage(Resources.GetString("CDJobBeginningExportPhase"))))
			{
				return ContentDeploymentJobStatus.Cancelled;
			}
			if (!IsTestRun && !IsQuickDeployJob)
			{
				FlushWebsFromRecycleBin();
			}
			ULS.SendTraceTag(879846776u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.DoServerToServer():  Exporting the data from source site collection for Job '{0}'", Name);
			ContentDeploymentSqlSnapshotSetting contentDeploymentSqlSnapshotSetting = SqlSnapshotSetting;
			if (OverrideSettings != null && !string.IsNullOrEmpty(OverrideSettings.SourceDatabaseSnapshotName))
			{
				if (contentDeploymentSqlSnapshotSetting == ContentDeploymentSqlSnapshotSetting.CreateNew)
				{
					ULS.SendTraceTag(1701393768u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.DoServerToServer(): Job '{0}' is set to SqlSnapshotSetting=CreateNew, but the override settings specify a specific snapshot to use: '{1}'. Will attempt to use the sopecified snapshot.", Name, OverrideSettings.SourceDatabaseSnapshotName);
				}
				contentDeploymentSqlSnapshotSetting = ContentDeploymentSqlSnapshotSetting.None;
				FindAndSetSqlSnapshotForExport(OverrideSettings.SourceDatabaseSnapshotName);
			}
			else if (contentDeploymentSqlSnapshotSetting == ContentDeploymentSqlSnapshotSetting.CreateNew)
			{
				CreateSqlSnapshotForExport();
			}
			SPExport export;
			try
			{
				export = new SPExport(exportSettings);
				export.Error += export_Error;
				CleanupExportLogsIfNeeded();
				try
				{
					using (new JobProgressUpdater(this, export))
					{
						using CancelChecker cancelChecker = new CancelChecker(this, export);
						try
						{
							export.Run();
						}
						catch (SPException ex)
						{
							if (cancelChecker.WasDeploymentOperationCancelled)
							{
								ULS.SendTraceWithCallStackTag(1702179434u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.High, "ContentDeploymentJob.DoServerToServer(): caught exception '{0}'. Export was cancelled. So treating as cancel.", ex.ToString());
								return ContentDeploymentJobStatus.Cancelled;
							}
							throw;
						}
					}
				}
				catch (Exception ex2)
				{
					ULS.SendTraceWithCallStackTag(1664692848u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.DoServerToServer(): caught exception '{0}'.", ex2.ToString());
					ULSEvent.eventCmsCDExportFailed_ss.Send(Name, ex2.ToString());
					throw;
				}
				finally
				{
					UpdateReportWithExportLogInfo(exportSettings.LogFilePath);
				}
			}
			finally
			{
				if (contentDeploymentSqlSnapshotSetting == ContentDeploymentSqlSnapshotSetting.CreateNew)
				{
					DeleteSqlSnapshotAfterExport();
				}
			}
			ULS.SendTraceTag(879846777u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.DoServerToServer(): Completed Exporting the data from source site collection for Job '{0}'", Name);
			UpdateReportContentSize(CommonUtilities.GetDirectorySize(exportSettings.FileLocation));
			if (IsTestRun)
			{
				lastStatus = ContentDeploymentJobStatus.TestSuccess;
				UpdateLastStatus(lastStatus);
				return lastStatus;
			}
			if (IsJobMarkedForCancel())
			{
				return ContentDeploymentJobStatus.Cancelled;
			}
			string remoteAdminServerUrlToUse;
			using (ContentDeploymentPath contentDeploymentPath = ContentDeploymentPath.GetInstance(PathId))
			{
				remoteAdminServerUrlToUse = contentDeploymentPath.GetRemoteAdminServerUrlToUse();
				contentDeploymentRemoteImportSoapClient = new ContentDeploymentRemoteImportSoapClient(remoteAdminServerUrlToUse);
				contentDeploymentRemoteImportSoapClient.Credentials = contentDeploymentPath.GetCredentialCache(remoteAdminServerUrlToUse);
				contentDeploymentRemoteImportSoapClient.PreAuthenticate = true;
				if (IsJobMarkedForCancel())
				{
					return ContentDeploymentJobStatus.Cancelled;
				}
				ULS.SendTraceTag(879846778u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.DoServerToServer(): Creating the remote-import job for source-Job '{0}'", Name);
				try
				{
					remoteJobId = contentDeploymentRemoteImportSoapClient.CreateJob(Description, Id, contentDeploymentPath.DestinationServerUri.OriginalString, contentDeploymentPath.DestinationSiteCollection, contentDeploymentPath.IncludeSecurity, contentDeploymentPath.IncludeUserInfoDateTime, contentDeploymentPath.EnableEventReceivers, contentDeploymentPath.EnableCompression);
				}
				catch (WebException ex3)
				{
					ULS.SendTraceWithCallStackTag(1664692849u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.DoServerToServer(): caught exception '{0}'.", ex3.ToString());
					ULSEvent.eventCmsCDRemoteConnectionFailed_ss.Send(Name, ex3.ToString());
					throw;
				}
			}
			UpdateReportWithRemoteImportJobName();
			try
			{
				if (!UploadFilesToRemoteServer(remoteJobId, remoteAdminServerUrlToUse))
				{
					return ContentDeploymentJobStatus.Cancelled;
				}
			}
			catch (WebException ex4)
			{
				ULS.SendTraceWithCallStackTag(1664692850u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.DoServerToServer(): caught exception '{0}'.", ex4.ToString());
				ULSEvent.eventCmsCDTransferFailed_s.Send(Name, ex4.ToString());
				throw;
			}
			ULS.SendTraceTag(828860211u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.DoServerToServer(): Performing import operation on remote server for Job '{0}'", Name);
			if (UpdateLastStatusCheckCancel(ContentDeploymentJobStatus.ImportInProgress, CreateJobProgressReportMessage(Resources.GetString("CDJobBeginningRemoteImportPhase"))))
			{
				return ContentDeploymentJobStatus.Cancelled;
			}
			ContentDeploymentRemoteJobStatus contentDeploymentRemoteJobStatus = DoRemoteImportOperation(contentDeploymentRemoteImportSoapClient, remoteJobId);
			ReportMessage message = null;
			JobItemUpdateMethod jobItemUpdateCallBack = null;
			try
			{
				if (contentDeploymentRemoteJobStatus.Status == ContentDeploymentJobStatus.Success)
				{
					lastStatus = ContentDeploymentJobStatus.Success;
					if (IsQuickDeployJob)
					{
						ClearQuickDeployObjects();
					}
					else
					{
						UpdateDeploymentTimes(export.Settings, null);
					}
				}
				else if (contentDeploymentRemoteJobStatus.Status == ContentDeploymentJobStatus.ImportTimedOut)
				{
					lastStatus = ContentDeploymentJobStatus.ImportTimedOut;
					message = new ReportMessage(DeployUtilities.GetJobStatusMessageFromStatusCode(lastStatus, Name), MessageSeverity.Error, LastStatus.ToString(), Resources.GetString("CDErrorImportTimoutErrorMessage"), null, null);
					jobItemUpdateCallBack = delegate(ContentDeploymentJob job)
					{
						job.LastRemoteJobId = remoteJobId;
						job.LastExportChangeToken = export.Settings.CurrentChangeToken;
					};
					ULSEvent.eventCmsCDImportJobTimedOut_s.Send(Name);
				}
				else
				{
					ULS.SendTraceTag(1664692851u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.DoServerToServer(): remote import operation for Job '{0}' returned status='{1}'. Interpreting as failure.", Name, contentDeploymentRemoteJobStatus.Status);
					lastStatus = ContentDeploymentJobStatus.Failure;
					ULSEvent.eventCmsCDImportFailed_ss.Send(Name, "");
				}
			}
			finally
			{
				UpdateLastStatus(lastStatus, jobItemUpdateCallBack, contentDeploymentRemoteJobStatus, message);
			}
			return lastStatus;
		}
		catch (Exception ex5)
		{
			ULS.SendTraceWithCallStackTag(1664692852u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.DoServerToServer(): caught exception '{0}'.", ex5.ToString());
			ULS.SendTraceTag(879846960u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Unexpected, "ContentDeploymentJob.DoServerToServer(): Failed DoServerToServer() operation for Job '{0}'. Exception: '{1}'. ", Name, ex5.ToString());
			UpdateLastStatus(GetFailedJobStatus());
			throw;
		}
		finally
		{
			try
			{
				DeleteTemporaryFiles();
			}
			finally
			{
				try
				{
					if (contentDeploymentRemoteImportSoapClient != null && !remoteJobId.Equals(Guid.Empty) && LastStatus != ContentDeploymentJobStatus.ImportTimedOut)
					{
						contentDeploymentRemoteImportSoapClient.DeleteJob(remoteJobId);
					}
				}
				finally
				{
					contentDeploymentRemoteImportSoapClient?.Dispose();
				}
			}
			ULS.SendTraceTag(828860213u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.DoServerToServer(): Completing ServerToServer operation for Job '{0}'", Name);
		}
	}

	private void FindAndSetSqlSnapshotForExport(string snapshotName)
	{
		ULS.SendTraceTag(1701393769u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.FindSqlSnapshotForExport(): Job '{0}' is set to use specific SQLSnapshot:'{1}'.", Name, snapshotName);
		using SPSite sPSite = new SPSite(Path.SourceSiteUrl);
		SPContentDatabase contentDatabase = sPSite.ContentDatabase;
		if (!ContentDeploymentJobUtils.DoesDatabaseSupportSnapshots(contentDatabase))
		{
			ULS.SendTraceWithCallStackTag(1701393770u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Unexpected, "ContentDeploymentJob.FindSqlSnapshotForExport(): Job '{0}': source database '{1}' does not support sql snapshots.", Name, (contentDatabase != null) ? contentDatabase.Name : "NULL");
			throw new ContentDeploymentException(Resources.GetString("CDSqlSnapshotNotSupportedMessage"));
		}
		SPDatabaseSnapshot sPDatabaseSnapshot = null;
		try
		{
			sPDatabaseSnapshot = ContentDeploymentJobUtils.FindSnapshot(contentDatabase, snapshotName);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1701393771u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.FindSqlSnapshotForExport(): Job '{0}': Failed to find specified snapshot '{1}'. Exception:'{2}'.", Name, snapshotName, ex.ToString());
			throw;
		}
		ULS.SendTraceTag(1701393772u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.FindSqlSnapshotForExport(): Job '{0}': found sql snapshot '{1}'.", Name, snapshotName);
		UpdateSqlSnapshotStatus(CreateSqlSnapshotReportMessage(MessageSeverity.Informational, Resources.GetString("CDReportSqlSnapshotFoundTitle"), Resources.GetFormattedString("CDReportSqlSnapshotFoundMessage", snapshotName)), snapshotName, updateListItem: false);
		SetUnattachedDBForSnapshotExport(sPDatabaseSnapshot, sPSite);
	}

	private void SetUnattachedDBForSnapshotExport(SPDatabaseSnapshot snapshot, SPSite sourceSite)
	{
		SPContentDatabase sPContentDatabase = SPContentDatabase.CreateUnattachedContentDatabase(snapshot.ConnectionString);
		exportSettings.UnattachedContentDatabase = sPContentDatabase;
		exportSettings.SiteUrl = sPContentDatabase.Sites[sourceSite.ServerRelativeUrl].Url;
	}

	private void CreateSqlSnapshotForExport()
	{
		ULS.SendTraceTag(946698096u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.CreateSqlSnapshotForExport(): Job '{0}' is set to use SQLSnapshot.", Name);
		using SPSite sPSite = new SPSite(Path.SourceSiteUrl);
		SPContentDatabase contentDatabase = sPSite.ContentDatabase;
		if (!ContentDeploymentJobUtils.DoesDatabaseSupportSnapshots(contentDatabase))
		{
			ULS.SendTraceWithCallStackTag(946698097u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Unexpected, "ContentDeploymentJob.CreateSqlSnapshotForExport(): Job '{0}': source database '{1}' does not support sql snapshots.", Name, contentDatabase.Name);
			throw new ContentDeploymentException(Resources.GetString("CDSqlSnapshotNotSupportedMessage"));
		}
		string text = null;
		SPDatabaseSnapshot sPDatabaseSnapshot = null;
		sourceContentDatabaseName = contentDatabase.Name;
		sourceContentDatabaseServer = contentDatabase.Server;
		try
		{
			sPDatabaseSnapshot = ContentDeploymentJobUtils.CreateSnapshot(contentDatabase);
			text = sPDatabaseSnapshot.Name;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(946698098u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Unexpected, "ContentDeploymentJob.CreateSqlSnapshotForExport(): Job '{0}': Failed to create snapshot. Exception: '{1}'", Name, ex.ToString());
			UpdateSqlSnapshotStatus(CreateSqlSnapshotReportMessage(MessageSeverity.Error, Resources.GetString("CDReportSqlSnapshotCreationFailedTitle"), Resources.GetFormattedString("CDReportSqlSnapshotCreationFailedMessage", ex.Message)), null, updateListItem: false);
			throw;
		}
		ULS.SendTraceTag(946698099u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.CreateSqlSnapshotForExport(): Job '{0}': created sql snapshot '{1}'.", Name, text);
		UpdateSqlSnapshotStatus(CreateSqlSnapshotReportMessage(MessageSeverity.Informational, Resources.GetString("CDReportSqlSnapshotCreatedTitle"), Resources.GetFormattedString("CDReportSqlSnapshotCreatedMessage", text, contentDatabase.Name, contentDatabase.Server)), text, updateListItem: true);
		SetUnattachedDBForSnapshotExport(sPDatabaseSnapshot, sPSite);
	}

	private void DeleteSqlSnapshotAfterExport()
	{
		exportSettings.UnattachedContentDatabase = null;
		DeleteCreatedSqlSnapshot(cleanup: false, updateItem: true);
		sourceContentDatabaseName = null;
		sourceContentDatabaseServer = null;
	}

	private void CleanupSqlSnapshotIfNeeded(bool updateItem)
	{
		DeleteCreatedSqlSnapshot(cleanup: true, updateItem);
	}

	private void DeleteCreatedSqlSnapshot(bool cleanup, bool updateItem)
	{
		string createdSnapshotName = CreatedSnapshotName;
		if (!string.IsNullOrEmpty(createdSnapshotName))
		{
			if (cleanup)
			{
				ULS.SendTraceTag(946698100u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.DeleteCreatedSqlSnapshot(): Job '{0}': found existing associated sql snapshot '{1}'. Will attempt to delete.", Name, createdSnapshotName);
			}
			bool flag = false;
			string text = string.Empty;
			try
			{
				using (SPSite sPSite = new SPSite(Path.SourceSiteUrl))
				{
					ContentDeploymentJobUtils.DeleteSnapshot(sPSite.ContentDatabase, createdSnapshotName);
				}
				flag = true;
			}
			catch (Exception ex)
			{
				flag = false;
				ULS.SendTraceTag(946698101u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Unexpected, "ContentDeploymentJob.DeleteCreatedSqlSnapshot(): Job '{0}': failed deleting snapshot '{1}'. Exception: '{2}'.", Name, createdSnapshotName, ex.ToString());
				text = ex.Message;
			}
			ReportMessage message = null;
			if (!cleanup)
			{
				message = ((!flag) ? CreateSqlSnapshotReportMessage(MessageSeverity.Error, Resources.GetString("CDReportSqlSnapshotDeletionFailedTitle"), Resources.GetFormattedString("CDReportSqlSnapshotDeletionFailedMessage", text)) : CreateSqlSnapshotReportMessage(MessageSeverity.Informational, Resources.GetString("CDReportSqlSnapshotDeletedTitle"), Resources.GetFormattedString("CDReportSqlSnapshotDeletedMessage", createdSnapshotName, sourceContentDatabaseName, sourceContentDatabaseServer)));
			}
			UpdateSqlSnapshotStatus(message, null, flag && updateItem);
		}
		else if (!cleanup)
		{
			ULS.SendTraceTag(946698102u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Unexpected, "ContentDeploymentJob.DeleteCreatedSqlSnapshot(): Job '{0}': doesn't have job's associated sql snapshot name set.", Name);
		}
	}

	private void CollectSQMData()
	{
		checked
		{
			if (JobType == ContentDeploymentJobType.ServerToServer && !IsTestRun)
			{
				ULS.SendTraceTag(946305381u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.CollectSQMData(): Content deployment SQM data: {0}, {1}, {2}", (uint)SQMDeploymentJobType, SQMDeploymentJobFlags, SQMDeploymentJobTotalTime);
				SQM.AddTo3WideStream(SQMDP.DATAID_CMSDEPLOYMENTJOBSSTREAM, (uint)SQMDeploymentJobType, SQMDeploymentJobFlags, SQMDeploymentJobTotalTime);
			}
		}
	}

	private ContentDeploymentJobReport TryGetJobsLastReport()
	{
		ContentDeploymentJobReport result = null;
		if (LastReportId != Guid.Empty)
		{
			try
			{
				result = LastReport;
			}
			catch (ArgumentOutOfRangeException ex)
			{
				ULS.SendTraceTag(1668967732u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Unexpected, "ContentDeploymentJob.TryGetJobsLastReport : could not find Job's Last Report. Job Name '{0}', ReportId = '{1}', exception = '{2}'.", Name, LastReportId, ex.ToString());
			}
		}
		return result;
	}

	private void GetExportObjects()
	{
		DateTime dateTime = DateTime.MinValue;
		if (OverrideSettings == null)
		{
			exportSettings.ExportMethod = ExportMethod;
		}
		else
		{
			exportSettings.ExportMethod = OverrideSettings.ExportMethod;
			if (OverrideSettings.ExportMethod == SPExportMethodType.ExportChanges && OverrideSettings.ExportChangesSinceDate > DateTime.MinValue)
			{
				dateTime = OverrideSettings.ExportChangesSinceDate;
			}
		}
		AddRootWebToExportObjectCollection();
		DeploymentStatusDictionary deploymentStatusDictionary = Path.DeploymentStatusDictionary;
		foreach (SPExportObject exportObject in ExportObjects)
		{
			string text = exportObject.Url.ToUpperInvariant();
			if (dateTime > DateTime.MinValue)
			{
				switch (exportObject.Type)
				{
				case SPDeploymentObjectType.Site:
					exportObject.ExportChangeToken = new SPChangeToken(SPChangeCollection.CollectionScope.Site, exportObject.Id, OverrideSettings.ExportChangesSinceDate).ToString();
					break;
				case SPDeploymentObjectType.Web:
					exportObject.ExportChangeToken = new SPChangeToken(SPChangeCollection.CollectionScope.Web, exportObject.Id, OverrideSettings.ExportChangesSinceDate).ToString();
					break;
				default:
					ULS.SendTraceWithCallStackTag(876115058u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Unexpected, "ContentDeploymentJob.GetExportObjects(): Unknown SPExportObject.Type (ie, it is not site or web) '{0}'", exportObject.Type.ToString());
					throw new ArgumentOutOfRangeException("exportObject.ExportChangeToken");
				}
			}
			else if (deploymentStatusDictionary.ContainsKey(text) && deploymentStatusDictionary[text].IncludeDescendants >= exportObject.IncludeDescendants)
			{
				exportObject.ExportChangeToken = deploymentStatusDictionary[text].LastExportChangeToken;
			}
			else
			{
				exportObject.ExportChangeToken = null;
				if (exportSettings.ExportMethod == SPExportMethodType.ExportChanges)
				{
					ULS.SendTraceTag(876115059u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.GetExportObjects(): Performing a full deployment for object at '{0}' in Job named '{1}' in path named '{2}' since we don't have a lastExportChangeToken for it", text, Name, Path.Name);
				}
			}
		}
		bool flag = exportSettings.ExportMethod == SPExportMethodType.ExportChanges;
		bool flag2 = true;
		foreach (SPExportObject exportObject2 in ExportObjects)
		{
			exportSettings.ExportObjects.Add(exportObject2);
			if (flag && flag2 && !string.IsNullOrEmpty(exportObject2.ExportChangeToken))
			{
				flag2 = false;
			}
		}
		if (flag && flag2)
		{
			exportSettings.ExportMethod = SPExportMethodType.ExportAll;
		}
	}

	private void GetRootObjectsToExport()
	{
		DeploymentStatusDictionary deploymentStatusDictionary = Path.DeploymentStatusDictionary;
		SPSite sourceSite = new SPSite(Path.SourceSiteUrl);
		try
		{
			if (!PublishingSite.IsPublishingSite(sourceSite))
			{
				return;
			}
			Guid variationLabelsListId = Guid.Empty;
			Guid variationLabelsWebId = Guid.Empty;
			Guid relationshipsListId = Guid.Empty;
			Guid relationshipsListWebId = Guid.Empty;
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				SPList sPList = null;
				SPList sPList2 = null;
				using VariationSettings variationSettings = VariationSettingsFactory.CreateVariationSettings(sourceSite);
				sPList = variationSettings.VariationLabelsList;
				variationLabelsListId = sPList.ID;
				variationLabelsWebId = sPList.ParentWeb.ID;
				sPList2 = variationSettings.GlobalRelationshipList;
				relationshipsListId = sPList2.ID;
				relationshipsListWebId = sPList2.ParentWeb.ID;
			});
			if (variationLabelsListId != Guid.Empty)
			{
				SPExportObject sPExportObject = new SPExportObject(variationLabelsListId, SPDeploymentObjectType.List, variationLabelsWebId, excludeChildren: false);
				if (deploymentStatusDictionary.ContainsKey(variationLabelsListId.ToString()))
				{
					sPExportObject.ExportChangeToken = deploymentStatusDictionary[variationLabelsListId.ToString()].LastExportChangeToken;
				}
				else
				{
					_ = exportSettings.ExportMethod;
				}
				exportSettings.ExportObjects.Add(sPExportObject);
			}
			if (relationshipsListId != Guid.Empty)
			{
				SPExportObject sPExportObject2 = new SPExportObject(relationshipsListId, SPDeploymentObjectType.List, relationshipsListWebId, excludeChildren: false);
				if (deploymentStatusDictionary.ContainsKey(relationshipsListId.ToString()))
				{
					sPExportObject2.ExportChangeToken = deploymentStatusDictionary[relationshipsListId.ToString()].LastExportChangeToken;
				}
				else if (exportSettings.ExportMethod == SPExportMethodType.ExportAll && exportSettings.ExportMethod == SPExportMethodType.ExportAll && IsQuickDeployJob)
				{
					sPExportObject2.IncludeDescendants = SPIncludeDescendants.None;
				}
				exportSettings.ExportObjects.Add(sPExportObject2);
			}
		}
		finally
		{
			if (sourceSite != null)
			{
				((IDisposable)sourceSite).Dispose();
			}
		}
	}

	private static string GetAndEnsureCDTempFolder()
	{
		string temporaryFolder = ContentDeploymentConfiguration.GetInstance().TemporaryFolder;
		EnsureFolder(temporaryFolder);
		return temporaryFolder;
	}

	internal static void EnsureFolder(string path)
	{
		SecurityContext.RunAsProcess(delegate
		{
			DirectoryInfo directoryInfo = new DirectoryInfo(path);
			if (!directoryInfo.Exists)
			{
				CreateDirectoryAsProcessAccount(path);
			}
		});
	}

	private static void RemoveRecordsEventReceivers(string siteUrl)
	{
		ULS.SendTraceTag(1698118007u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.RemoveRecordsEventReceivers : Entering");
		if (!string.IsNullOrEmpty(siteUrl))
		{
			using SPSite site = new SPSite(siteUrl);
			ContentIterator ci = new ContentIterator();
			ci.ProcessSite(site, delegate(SPWeb web)
			{
				ULS.SendTraceTag(1698118008u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.RemoveRecordsEventReceivers : Processing web '{0}'", (web == null) ? string.Empty : web.Url);
				if (web != null && IsHoldOrIPREnabled(web))
				{
					ULS.SendTraceTag(1698118009u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.RemoveRecordsEventReceivers : Web '{0}' has holds or IPR enabled", (web == null) ? string.Empty : web.Url);
					ci.ProcessLists(web.Lists, delegate(SPList list)
					{
						ULS.SendTraceTag(1698118010u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.RemoveRecordsEventReceivers : Processing list '{0}' in web '{1}'", (list == null || list.RootFolder == null) ? string.Empty : list.RootFolder.Url, (web == null) ? string.Empty : web.Url);
						if (list != null && CommonUtilities.IsHoldOrRecordsEnabled(list))
						{
							CleanUpHoldRecordsListEventReceivers(list);
						}
					}, delegate(SPList list, Exception ex)
					{
						ULS.SendTraceTag(1698128176u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Unexpected, "ContentDeploymentJob.RemoveRecordsEventReceivers operation failed for list '{0}' in web '{1}' due to exception : '{2}'", (list == null || list.RootFolder == null) ? string.Empty : list.RootFolder.Url, (web == null) ? string.Empty : web.Url, ex.ToString());
						return false;
					});
				}
			}, delegate(SPWeb web, Exception ex)
			{
				ULS.SendTraceWithCallStackTag(1698128177u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Unexpected, "ContentDeploymentJob.RemoveRecordsEventReceivers operation failed for web '{0}' due to exception : '{1}'", (web == null) ? string.Empty : web.Url, ex.ToString());
				ULS.SendExceptionTag(1698128178u, ULSCat.msoulscat_CMS_ContentPropagation, ex);
				return false;
			});
		}
		ULS.SendTraceTag(1698128179u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.RemoveRecordsEventReceivers : Leaving");
	}

	private static void RemovePreservationProperties(string siteUrl)
	{
		ULS.SendTraceTag(124864u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.RemovePreservationProperties : Entering");
		if (!string.IsNullOrEmpty(siteUrl))
		{
			using SPSite sPSite = new SPSite(siteUrl);
			SPWeb rootWeb = sPSite.RootWeb;
			if (rootWeb.Properties.ContainsKey("AllWebHolds"))
			{
				SPEventReceiverDefinitionCollection eventReceivers = sPSite.EventReceivers;
				rootWeb.Properties["AllWebHolds"] = null;
				rootWeb.Properties.Update();
				RemoveEventHandlerIgnoreException(eventReceivers, "PreservationSiteEventReceiver", SPEventReceiverType.ItemCheckingIn);
				RemoveEventHandlerIgnoreException(eventReceivers, "PreservationSiteEventReceiver", SPEventReceiverType.ItemDeleting);
				RemoveEventHandlerIgnoreException(eventReceivers, "PreservationSiteEventReceiver", SPEventReceiverType.ItemUpdating);
				RemoveEventHandlerIgnoreException(eventReceivers, "PreservationSiteEventReceiver", SPEventReceiverType.ItemVersionDeleting);
				RemoveEventHandlerIgnoreException(eventReceivers, "PreservationListEventReceiver", SPEventReceiverType.ListDeleting);
				RemoveEventHandlerIgnoreException(eventReceivers, "PreservationWebEventReceiver", SPEventReceiverType.WebDeleting);
				string holdsUrl = UrlName.GetHoldsUrl(sPSite);
				rootWeb.Files.Delete(SPUrlUtility.CombineUrl(holdsUrl, "HoldInfo.Xml"));
			}
		}
		ULS.SendTraceTag(124865u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.RemovePreservationProperties : Leaving");
	}

	private static bool IsHoldOrIPREnabled(SPWeb web)
	{
		bool result = false;
		if (web != null && web.Properties != null)
		{
			result = web.Properties.ContainsKey("IsHoldEnabled") || web.Properties.ContainsKey("ecm_WebHasIPREnabled");
		}
		return result;
	}

	private static void CleanUpHoldRecordsListEventReceivers(SPList list)
	{
		if (list == null || list.EventReceivers == null)
		{
			ULS.SendTraceTag(1698128180u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.CleanUpHoldRecordsListEventReceivers(): Failed to remove event handlers since list is null or list.EventReceivers is null");
			return;
		}
		ULS.SendTraceTag(1698128181u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.CleanUpHoldRecordsListEventReceivers(): Removing event handlers for holds & records");
		RemoveEventHandlerIgnoreException(list.EventReceivers, "ECM_RecordEventReceiver", SPEventReceiverType.ItemUpdating);
		RemoveEventHandlerIgnoreException(list.EventReceivers, "ECM_RecordEventReceiver", SPEventReceiverType.ItemUncheckingOut);
		RemoveEventHandlerIgnoreException(list.EventReceivers, "ECM_RecordEventReceiver", SPEventReceiverType.ItemCheckingIn);
		RemoveEventHandlerIgnoreException(list.EventReceivers, "ECM_RecordEventReceiver", SPEventReceiverType.ItemDeleting);
		RemoveEventHandlerIgnoreException(list.EventReceivers, "ECM_RecordEventReceiver", SPEventReceiverType.ItemFileMoving);
		RemoveEventHandlerIgnoreException(list.EventReceivers, "ECM_RecordEventReceiver", SPEventReceiverType.ItemAdded);
		RemoveEventHandlerIgnoreException(list.EventReceivers, "ECM_RecordEventReceiver", SPEventReceiverType.ItemCheckedIn);
		RemoveEventHandlerIgnoreException(list.EventReceivers, "ECM_RecordEventReceiver", SPEventReceiverType.ItemUpdated);
		ULS.SendTraceTag(1698128182u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.CleanUpHoldRecordsListEventReceivers(): Removing event handlers for holds & records complete.");
	}

	private static void RemoveEventHandlerIgnoreException(SPEventReceiverDefinitionCollection eventReceivers, string eventReceiverName, SPEventReceiverType eventReceiverType)
	{
		try
		{
			CommonUtilities.RemoveEventHandler(eventReceivers, eventReceiverName, eventReceiverType);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1698128183u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.High, "ContentDeploymentJob.RemoveEventHandlerIgnoreException(): Failed to remove event handler '{0}' of  type '{1}' due to exception : '{2}'", eventReceiverName, eventReceiverType, ex.ToString());
		}
	}

	private void InitializeExportSettings()
	{
		string pathForJobsPrimeLogs = GetPathForJobsPrimeLogs(Id);
		exportSettings = new SPExportSettings();
		exportSettings.BaseFileName = "ExportedFiles.cab";
		exportSettings.CommandLineVerbose = false;
		exportSettings.LogFilePath = GetLogFilePath(pathForJobsPrimeLogs, "ExportLog_{0}.{1}");
		exportSettings.FileLocation = GetPathForLocalJob(Id);
		exportSettings.OverwriteExistingDataFile = true;
		exportSettings.IncludeSecurity = Path.IncludeSecurity;
		exportSettings.SiteUrl = Path.SourceSiteUrl;
		exportSettings.IncludeVersions = SPIncludeVersions.LastMajorAndMinor;
		exportSettings.FileMaxSize = ContentDeploymentConfiguration.GetInstance().FileMaxSize;
		exportSettings.FileCompression = Path.EnableCompression;
		exportSettings.TestRun = IsTestRun;
		if (!IsQuickDeployJob)
		{
			GetExportObjects();
		}
		else
		{
			GetQuickDeployObjects();
		}
		if (IsQuickDeployJob)
		{
			GetRootObjectsToExport();
		}
		EnsureFolder(exportSettings.FileLocation);
		EnsureFolder(pathForJobsPrimeLogs);
	}

	private static string GetLogFilePath(string folder, string fileNameTemplate)
	{
		return System.IO.Path.Combine(folder, string.Format(CultureInfo.InvariantCulture, fileNameTemplate, new object[2]
		{
			DateTime.UtcNow.ToString("yyyyMMdd_HHmmss", CultureInfo.InvariantCulture),
			"log"
		}));
	}

	internal SPImportSettings GetImportSettingsToUse()
	{
		string pathForJobsPrimeLogs = GetPathForJobsPrimeLogs(RemoteSourceJobId);
		SPImportSettings sPImportSettings = new SPImportSettings();
		sPImportSettings.FileLocation = GetPathForRemoteJob(Id);
		if (JobType == ContentDeploymentJobType.RemoteImport)
		{
			sPImportSettings.SiteUrl = RemoteJobDestinationSiteUrl;
			sPImportSettings.IncludeSecurity = RemoteJobIncludeSecurity;
			sPImportSettings.UserInfoDateTime = RemoteJobIncludeUserInfoDateTime;
			sPImportSettings.SuppressAfterEvents = !RemoteEnableEventReceivers;
			sPImportSettings.FileCompression = RemoteFileCompression;
		}
		if (sPImportSettings.FileCompression)
		{
			sPImportSettings.BaseFileName = "ExportedFiles.cab";
		}
		sPImportSettings.CommandLineVerbose = false;
		sPImportSettings.LogFilePath = GetLogFilePath(pathForJobsPrimeLogs, "ImportLog_{0}.{1}");
		sPImportSettings.RetainObjectIdentity = true;
		sPImportSettings.UpdateVersions = SPUpdateVersions.Append;
		sPImportSettings.ActivateSolutions = true;
		sPImportSettings.IncludeUserCustomAction = SPIncludeUserCustomAction.None;
		EnsureFolder(pathForJobsPrimeLogs);
		return sPImportSettings;
	}

	internal static string GetPathForLocalJob(Guid jobId)
	{
		return System.IO.Path.Combine(GetAndEnsureCDTempFolder(), jobId.ToString());
	}

	internal static string GetPathForJobsPrimeLogs(Guid jobId)
	{
		return System.IO.Path.Combine(System.IO.Path.Combine(GetAndEnsureCDTempFolder(), "ImportExportLogs"), jobId.ToString());
	}

	internal static string GetPathForRemoteJob(Guid remoteJobId)
	{
		return GetPathForLocalJob(remoteJobId);
	}

	internal static void CreateDirectoryAsProcessAccount(string path)
	{
		SecurityContext.RunAsProcess(delegate
		{
			DirectoryInfo directoryInfo = new DirectoryInfo(path);
			directoryInfo.Create();
			DirectorySecurity accessControl = directoryInfo.GetAccessControl();
			accessControl.SetAccessRuleProtection(isProtected: true, preserveInheritance: false);
			accessControl.SetAccessRule(new FileSystemAccessRule(new SecurityIdentifier(WellKnownSidType.BuiltinAdministratorsSid, null), FileSystemRights.FullControl, InheritanceFlags.ContainerInherit | InheritanceFlags.ObjectInherit, PropagationFlags.None, AccessControlType.Allow));
			accessControl.SetAccessRule(new FileSystemAccessRule(new SecurityIdentifier(WellKnownSidType.LocalSystemSid, null), FileSystemRights.FullControl, InheritanceFlags.ContainerInherit | InheritanceFlags.ObjectInherit, PropagationFlags.None, AccessControlType.Allow));
			accessControl.SetAccessRule(new FileSystemAccessRule(new SecurityIdentifier(WellKnownSidType.NetworkServiceSid, null), FileSystemRights.FullControl, InheritanceFlags.ContainerInherit | InheritanceFlags.ObjectInherit, PropagationFlags.None, AccessControlType.Allow));
			accessControl.SetAccessRule(new FileSystemAccessRule(new NTAccount("WSS_ADMIN_WPG"), FileSystemRights.FullControl, InheritanceFlags.ContainerInherit | InheritanceFlags.ObjectInherit, PropagationFlags.None, AccessControlType.Allow));
			directoryInfo.SetAccessControl(accessControl);
		});
	}

	internal static void DeleteDirectoryAsProcessAccount(string path)
	{
		SecurityContext.RunAsProcess(delegate
		{
			DirectoryInfo directoryInfo = new DirectoryInfo(path);
			if (directoryInfo.Exists)
			{
				directoryInfo.Delete(recursive: true);
			}
		});
	}

	internal static bool HasReport(ContentDeploymentJobStatus lastStatus)
	{
		bool result = true;
		if (lastStatus == ContentDeploymentJobStatus.NotAvailable || lastStatus == ContentDeploymentJobStatus.Preparing)
		{
			result = false;
		}
		return result;
	}

	internal bool IsJobCancelable()
	{
		ContentDeploymentJobStatus lastStatus = LastStatus;
		if (IsJobRunningOrPreparing())
		{
			if (lastStatus != ContentDeploymentJobStatus.CancelInProgress && lastStatus != ContentDeploymentJobStatus.ImportInProgress)
			{
				return lastStatus != ContentDeploymentJobStatus.ImportTimedOut;
			}
			return false;
		}
		return false;
	}

	internal bool IsJobRunning()
	{
		ContentDeploymentJobStatus lastStatus = LastStatus;
		return IsJobRunning(lastStatus);
	}

	internal bool IsJobRunningOrPreparing()
	{
		ContentDeploymentJobStatus lastStatus = LastStatus;
		return IsJobRunningOrPreparing(lastStatus);
	}

	private static bool IsJobRunning(ContentDeploymentJobStatus lastStatus)
	{
		if (lastStatus != ContentDeploymentJobStatus.ExportInProgress && lastStatus != ContentDeploymentJobStatus.ImportInProgress && lastStatus != ContentDeploymentJobStatus.TransferInProgress)
		{
			return lastStatus == ContentDeploymentJobStatus.TestExporting;
		}
		return true;
	}

	private static bool IsJobRunningOrPreparing(ContentDeploymentJobStatus lastStatus)
	{
		if (!IsJobRunning(lastStatus) && lastStatus != ContentDeploymentJobStatus.Preparing)
		{
			return lastStatus == ContentDeploymentJobStatus.ImportPreparing;
		}
		return true;
	}

	internal void CheckReportStatusVsTimerJobStatus()
	{
		if (IsJobRunning(LastReport.Status) && !IsJobsTimerJobRunning())
		{
			UpdateLastStatus(ContentDeploymentJobStatus.Failure, new ReportMessage(Resources.GetString("CDJobRIJobStausAndTimerJobStatusMismatchTitle"), MessageSeverity.Error, LastStatus.ToString(), Resources.GetString("CDJobRIJobStausAndTimerJobStatusMismatchDescription"), Resources.GetString("CDJobRIJobStausAndTimerJobStatusMismatchRecommendation"), null));
		}
	}

	private bool IsJobsTimerJobRunning()
	{
		SPRunningJobCollection runningJobs = Store.GetAdminWssService().RunningJobs;
		foreach (SPRunningJob item in runningJobs)
		{
			if (item.JobDefinitionId.Equals(LastAsyncRunJobId) || item.JobDefinitionId.Equals(TimerJobDefinitionId))
			{
				return item.Status == SPRunningJobStatus.Initialized || item.Status == SPRunningJobStatus.Pausing;
			}
		}
		return false;
	}

	internal bool IsJobRunnable()
	{
		if (IsJobStatusRunneable(LastStatus) && Path != null)
		{
			return Path.IsPathEnabled;
		}
		return false;
	}

	internal static bool IsJobRunnable(ContentDeploymentJob job, ContentDeploymentPath path)
	{
		if (job != null && IsJobStatusRunneable(job.LastStatus) && path != null && path.IsPathEnabled)
		{
			return job.PathId == path.Id;
		}
		return false;
	}

	private static bool IsJobStatusRunneable(ContentDeploymentJobStatus status)
	{
		if (!IsJobRunningOrPreparing(status) && status != ContentDeploymentJobStatus.ImportTimedOut)
		{
			return status != ContentDeploymentJobStatus.CancelInProgress;
		}
		return false;
	}

	internal void VerifyLastImportStatus()
	{
		ContentDeploymentJobStatus lastStatus = LastStatus;
		if (lastStatus == ContentDeploymentJobStatus.TransferInProgress)
		{
			int num = ContentDeploymentConfiguration.GetInstance().RemoteTimeout;
			if (num <= 0)
			{
				num = 600;
			}
			if (((DateTime)LastReport.ListItem["Modified"]).AddSeconds(num) > DateTime.Now)
			{
				ReportMessage message = new ReportMessage(DeployUtilities.GetJobStatusMessageFromStatusCode(ContentDeploymentJobStatus.Failure, Name), MessageSeverity.Error, LastStatus.ToString(), Resources.GetString("CDErrorImportTimoutCancelMessage"), null, null);
				UpdateLastStatus(ContentDeploymentJobStatus.Failure, message);
				RefetchListItem();
			}
		}
		else
		{
			FetchRemoteJobStatus();
		}
	}

	private void ExecuteJob(string callingTimerJobName, Guid timerJobId)
	{
		if (JobType != ContentDeploymentJobType.RemoteImport && Path != null && !Path.IsPathEnabled && !IsTestRun)
		{
			ULS.SendTraceTag(895841842u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.ExecuteJob(): Skipping ExecuteJob() for disabled path. JobInfo. Name: '{0}', Id:'{1}', JobType:'{2}', Description:'{3}' ", Name, Id.ToString(), JobType.ToString(), Description);
			MarkJobAsCancelled(timerJobId);
			return;
		}
		if (IsJobRunning())
		{
			ULS.SendTraceWithCallStackTag(1664692853u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.ExecuteJob(): Cannot run another instance of an already running job. JobName='{0}'.", Name);
			throw new ContentDeploymentException(Resources.GetFormattedString("CDErrorCannotStartAlreadyRunningJob", Name));
		}
		if (LastStatus == ContentDeploymentJobStatus.ImportTimedOut)
		{
			ULS.SendTraceWithCallStackTag(1664692854u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.ExecuteJob(): Cannot run timed out job. JobName='{0}'.", Name);
			throw new ContentDeploymentException(Resources.GetString("CDErrorCannotStartTimedOutJob"));
		}
		ULS.SendTraceTag(828860216u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.High, "ContentDeploymentJob.ExecuteJob(): Starting ExecuteJob() with JobInfo. Name: '{0}', Id:'{1}', JobType:'{2}', Description:'{3}' ", Name, Id.ToString(), JobType.ToString(), Description);
		RefetchListItem();
		ContentDeploymentJobStatus contentDeploymentJobStatus = ((JobType != ContentDeploymentJobType.RemoteImport) ? ContentDeploymentJobStatus.Preparing : ContentDeploymentJobStatus.ImportPreparing);
		DateTime utcNow = DateTime.UtcNow;
		DateTime endTime = utcNow;
		try
		{
			ReportMessage message = null;
			if (UpdateLastStatus(contentDeploymentJobStatus, utcNow, endTime, null, null, CreateJobProgressReportMessage(GetJobStartingMessageText(callingTimerJobName)), checkCancel: true))
			{
				contentDeploymentJobStatus = ContentDeploymentJobStatus.Cancelled;
			}
			else
			{
				if (JobType == ContentDeploymentJobType.ServerToServer)
				{
					DeleteTemporaryFiles(force: true);
				}
				message = null;
				switch (JobType)
				{
				case ContentDeploymentJobType.RemoteImport:
					contentDeploymentJobStatus = DoImport();
					break;
				case ContentDeploymentJobType.ServerToServer:
					contentDeploymentJobStatus = DoServerToServer();
					if (contentDeploymentJobStatus == ContentDeploymentJobStatus.Success || contentDeploymentJobStatus == ContentDeploymentJobStatus.TestSuccess)
					{
						message = CreateJobProgressReportMessage(Resources.GetFormattedString("CDJobCompletedSuccessfully", Name));
					}
					break;
				}
			}
			endTime = DateTime.UtcNow;
			UpdateLastStatus(contentDeploymentJobStatus, utcNow, endTime, message);
		}
		catch (Exception ex)
		{
			contentDeploymentJobStatus = GetFailedJobStatus();
			endTime = DateTime.UtcNow;
			UpdateLastStatus(contentDeploymentJobStatus, ex);
			ULS.SendTraceTag(879846961u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Unexpected, "ContentDeploymentJob.ExecuteJob(): Failed ExecuteJob() with JobInfo: Name: '{0}', Id:'{1}', JobType:'{2}', Description:'{3}'. Exception: '{4}' ", Name, Id.ToString(), JobType.ToString(), Description, ex.ToString());
			throw;
		}
		finally
		{
			RefetchListItem();
			LastAsyncRunJobId = Guid.Empty;
			UpdateJobListItem();
			RefetchListItem();
			SendEmailNotification();
			ULS.SendTraceTag(828860257u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.High, "ContentDeploymentJob.ExecuteJob(): Completed ExecuteJob() with JobInfo: Name: '{0}', Id:'{1}', JobType:'{2}', Description:'{3}' ", Name, Id.ToString(), JobType.ToString(), Description);
		}
	}

	internal bool CanCheckStatus()
	{
		if (LastStatus != ContentDeploymentJobStatus.ImportTimedOut)
		{
			if (LastRemoteJobId != Guid.Empty)
			{
				if (LastStatus != ContentDeploymentJobStatus.ImportPreparing)
				{
					return LastStatus == ContentDeploymentJobStatus.ImportInProgress;
				}
				return true;
			}
			return false;
		}
		return true;
	}

	internal void FetchRemoteJobStatus()
	{
		if (!CanCheckStatus())
		{
			return;
		}
		ULS.SendTraceTag(926442617u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.FetchRemoteJobStatus(): starting FetchRemoteJobStatus() with JobInfo. Name: '{0}', Id:'{1}', JobType:'{2}', Description:'{3}' ", Name, Id.ToString(), JobType.ToString(), Description);
		if (LastRemoteJobId == Guid.Empty)
		{
			ULS.SendTraceTag(926442618u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.FetchRemoteJobStatus(): Remote Job Id is missing. JobName='{0}'.", Name);
		}
		ContentDeploymentRemoteImportSoapClient contentDeploymentRemoteImportSoapClient = null;
		try
		{
			using (ContentDeploymentPath contentDeploymentPath = ContentDeploymentPath.GetInstance(PathId))
			{
				string remoteAdminServerUrlToUse = contentDeploymentPath.GetRemoteAdminServerUrlToUse();
				contentDeploymentRemoteImportSoapClient = new ContentDeploymentRemoteImportSoapClient(remoteAdminServerUrlToUse);
				contentDeploymentRemoteImportSoapClient.Credentials = contentDeploymentPath.GetCredentialCache(remoteAdminServerUrlToUse);
				contentDeploymentRemoteImportSoapClient.PreAuthenticate = true;
				contentDeploymentRemoteImportSoapClient.Timeout = 100000;
			}
			DateTime now = DateTime.Now;
			ContentDeploymentRemoteJobStatus contentDeploymentRemoteJobStatus = null;
			try
			{
				contentDeploymentRemoteJobStatus = contentDeploymentRemoteImportSoapClient.GetJobStatus(LastRemoteJobId);
			}
			catch (SoapException ex)
			{
				ULS.SendTraceWithCallStackTag(1664692855u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.FetchRemoteJobStatus(): caught exception '{0}'.", ex.ToString());
				if (now.AddMilliseconds(100000.0) > DateTime.Now)
				{
					ULS.SendTraceTag(926442800u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Unexpected, "ContentDeploymentJob.FetchRemoteJobStatus(): Unable to fetch remote job status. Request timed out. JobName='{0}'.", Name);
					return;
				}
				UpdateLastStatus(ContentDeploymentJobStatus.Failure, ex, delegate(ContentDeploymentJob job)
				{
					job.LastRemoteJobId = Guid.Empty;
					job.LastExportChangeToken = null;
				});
				RefetchListItem();
				ULS.SendTraceTag(926442801u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Unexpected, "ContentDeploymentJob.FetchRemoteJobStatus(): Failed to fetch remote job status for Job '{0}'. Exception: '{1}'. ", Name, ex.ToString());
				return;
			}
			UpdateLastImportStatus(contentDeploymentRemoteJobStatus, setEndTime: true, setStatusMsg: true);
			if (contentDeploymentRemoteJobStatus.Status == ContentDeploymentJobStatus.Success)
			{
				InitializeExportSettings();
				if (IsQuickDeployJob)
				{
					ClearQuickDeployObjects();
				}
				else
				{
					UpdateDeploymentTimes(exportSettings, LastExportChangeToken);
				}
			}
			if (!IsJobRunning(contentDeploymentRemoteJobStatus.Status))
			{
				contentDeploymentRemoteImportSoapClient.DeleteJob(LastRemoteJobId);
				RefetchListItem();
				LastRemoteJobId = Guid.Empty;
				LastExportChangeToken = null;
				UpdateJobListItem();
				if (contentDeploymentRemoteJobStatus.Status == ContentDeploymentJobStatus.Cancelled)
				{
					string description = Resources.GetString("CDErrorImportTimoutCancelMessage");
					LastReport.AddReportMessage(MessageSeverity.Error, DateTime.UtcNow, LastStatus.ToString(), LastStatusMessage, description, null, null);
				}
				else
				{
					LastReport.AddReportMessage(MessageSeverity.Informational, DateTime.UtcNow, LastStatus.ToString(), LastStatusMessage, null, null, null);
				}
				LastReport.Update();
			}
			RefetchListItem();
			LastReport.UpdateAll();
		}
		finally
		{
			contentDeploymentRemoteImportSoapClient?.Dispose();
		}
		ULS.SendTraceTag(926442802u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.FetchRemoteJobStatus(): Completed FetchRemoteJobStatus() with JobInfo: Name: '{0}', Id:'{1}', JobType:'{2}', Description:'{3}' ", Name, Id.ToString(), JobType.ToString(), Description);
	}

	/// <summary>Updates this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object.</summary>
	public void Update()
	{
		ULS.SendTraceWithCallStackTag(828860258u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.Update(): Begin. JobName: '{0}'", Name);
		Validate();
		if (isNewlyCreated)
		{
			EnsureTimerJob();
			isNewlyCreated = false;
		}
		if (TimerJobDefinition != null)
		{
			TimerJobDefinition.Update();
		}
		else
		{
			EnsureTimerJob();
			IsEnabled = false;
		}
		jobItem["ExportObjects"] = CommonUtilities.SerializeObjectToXml(ExportObjects);
		jobItem.Update();
		if (IsQuickDeployJob)
		{
			ContentDeploymentJobUtils.RetryWithElevatedPrivileges(delegate
			{
				using SPSite site = new SPSite(Path.SourceSiteUrl);
				if (IsEnabled)
				{
					AddEnabledQuickDeployJobToSite(site, Id);
				}
				else
				{
					DeleteDisabledQuickDeployJobFromSite(site, Id);
				}
			});
		}
		ULS.SendTraceTag(828860259u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.Update(): End. JobName: '{0}'", Name);
	}

	private void UpdateJobListItem()
	{
		if (exportObjects != null)
		{
			jobItem["ExportObjects"] = CommonUtilities.SerializeObjectToXml(exportObjects);
		}
		jobItem.Update();
	}

	private void AddRootWebToExportObjectCollection()
	{
		if (IsFullSiteDeploymentJob() || IsQuickDeployJob)
		{
			return;
		}
		using SPSite sPSite = new SPSite(Path.SourceSiteUrl);
		bool flag = false;
		foreach (SPExportObject exportObject in ExportObjects)
		{
			if (exportObject.Type == SPDeploymentObjectType.Web && (exportObject.Id == sPSite.RootWeb.ID || (exportObject.Url != null && string.Compare(exportObject.Url, sPSite.RootWeb.ServerRelativeUrl, StringComparison.OrdinalIgnoreCase) == 0)))
			{
				flag = true;
				break;
			}
		}
		if (!flag)
		{
			SPExportObject sPExportObject = new SPExportObject();
			sPExportObject.Type = SPDeploymentObjectType.Web;
			sPExportObject.IncludeDescendants = SPIncludeDescendants.Content;
			sPExportObject.ExcludeChildren = true;
			sPExportObject.Id = sPSite.RootWeb.ID;
			sPExportObject.Url = sPSite.RootWeb.ServerRelativeUrl;
			ExportObjects.Add(sPExportObject);
		}
	}

	/// <summary>Deletes this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object.</summary>
	public void Delete()
	{
		ULS.SendTraceWithCallStackTag(828860260u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.Delete(): Begin. JobName: '{0}'", Name);
		try
		{
			DeleteTemporaryFiles();
		}
		catch (Exception ex)
		{
			ULS.SendTraceWithCallStackTag(1664692856u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.Delete(): caught exception :'{0}'.", ex.ToString());
			ULSEvent.eventCmsCDDeleteTempFilesFailed_ss.Send(Name, ex.ToString());
		}
		try
		{
			DeletePrimeLogFiles();
		}
		catch (Exception ex2)
		{
			ULS.SendTraceWithCallStackTag(1664692857u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.Delete(): caught exception :'{0}'.", ex2.ToString());
			ULS.SendTraceTag(1664692858u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Unexpected, "ContentDeploymentJob.Delete(): failed to delete prime log files. JobName='{0}', Exception:'{1}'.", Name, ex2.ToString());
			ULS.SendExceptionTag(1664693040u, ULSCat.msoulscat_CMS_ContentPropagation, ex2);
		}
		try
		{
			if (IsQuickDeployJob)
			{
				RemoveAllQuickDeployInfoForJob(Path.SourceSiteUrl, Id);
			}
		}
		catch (Exception ex3)
		{
			ULS.SendTraceWithCallStackTag(1664693041u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.Delete(): caught exception :'{0}'.", ex3.ToString());
			ULSEvent.eventCmsCDDeleteQuickDeployItemFailed_ss.Send(Name, ex3.ToString());
		}
		try
		{
			TimerJobDefinition.Delete();
		}
		catch (Exception ex4)
		{
			ULS.SendTraceWithCallStackTag(1664693042u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.Delete(): caught exception :'{0}'.", ex4.ToString());
			ULSEvent.eventCmsCDDeleteTimerJobFailed_ss.Send(Name, ex4.ToString());
		}
		ListItemBasedReadOnlyCollection<ContentDeploymentJobReport> reports = Reports;
		checked
		{
			for (int num = reports.Count - 1; num >= 0; num--)
			{
				try
				{
					Reports.InternalDelete(num);
				}
				catch (Exception ex5)
				{
					ULS.SendTraceWithCallStackTag(1664693043u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.Delete(): caught exception :'{0}'.", ex5.ToString());
					ULSEvent.eventCmsCDDeleteReportFailed_ss.Send(Name, ex5.ToString());
				}
			}
			CleanupSqlSnapshotIfNeeded(updateItem: false);
			jobItem.Delete();
			ULS.SendTraceTag(895841843u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.Delete(): End");
		}
	}

	internal void InternalRun(bool runAsynchronously, string timerJobName, Guid timerJobId)
	{
		ULS.SendTraceWithCallStackTag(1664693044u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.Run(): Begin. JobName='{0}', Asynchronously='{1}', ExportSinceDate='{2}', ExportMethod='{3}', testRun='{4}', timerJobId='{5}'", Name, runAsynchronously, (OverrideSettings == null) ? "NULL" : OverrideSettings.ExportChangesSinceDate.ToString(), (OverrideSettings == null) ? "NULL" : OverrideSettings.ExportMethod.ToString(), IsTestRun, timerJobId);
		bool flag = false;
		lock (RunningJobsLock)
		{
			if (alreadyRunningJobs.ContainsKey(Id))
			{
				flag = true;
			}
			else
			{
				alreadyRunningJobs[Id] = true;
			}
		}
		try
		{
			if (flag)
			{
				ULS.SendTraceWithCallStackTag(1664693045u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.Run(): cannot run an already running job. JobName='{0}'.", Name);
				throw new ContentDeploymentException(Resources.GetFormattedString("CDErrorCannotStartAlreadyRunningJob", Name));
			}
			ValidateStatusIsNotNewlyCreated("Run()");
			if (JobType != ContentDeploymentJobType.RemoteImport && Path != null && !Path.IsPathEnabled && !IsTestRun)
			{
				ULS.SendTraceTag(895841844u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.High, "ContentDeploymentJob.Run(): Not executing job named '{0}' since path '{1}' is disabled", Name, Path.Name);
				MarkJobAsCancelledIfNeeded(timerJobId);
				return;
			}
			if (IsQuickDeployJob && !HasQuickDeployObjects())
			{
				ULS.SendTraceTag(1664311909u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.High, "ContentDeploymentJob.Run(): Not executing Quick Deploy job named '{0}' for path '{1}', since it has no items to deploy.", Name, (Path != null) ? Path.Name : string.Empty);
				RefetchListItem();
				LastRunTime = DateTime.UtcNow;
				UpdateJobListItem();
				RefetchListItem();
				MarkJobAsCancelledIfNeeded(timerJobId);
				return;
			}
			if (JobType != ContentDeploymentJobType.RemoteImport && HostingSupportEnabled && !TenantAdminContentDeploymentUtils.IsContentDeploymentEnabled(Path))
			{
				ULS.SendTraceTag(959869045u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.High, "ContentDeploymentJob.Run(): Not executing job named '{0}' since content deployment for source site '{1}' is disabled", Name, (Path != null) ? Path.SourceSiteUrl : string.Empty);
				MarkJobAsCancelledIfNeeded(timerJobId);
				return;
			}
			reportHelper = new JobReportHelper();
			EnsureLastReport();
			lock (MultipleJobsPerPathCheckLock)
			{
				if (JobType == ContentDeploymentJobType.ServerToServer && Path != null && ContentDeploymentConfiguration.GetInstance().BlockMultipleJobsPerPath)
				{
					ContentDeploymentJob contentDeploymentJob = null;
					foreach (ContentDeploymentJob job in Path.Jobs)
					{
						if (job.Id != Id && job.IsJobRunningOrPreparing())
						{
							contentDeploymentJob = job;
							break;
						}
					}
					if (contentDeploymentJob != null)
					{
						ULS.SendTraceTag(1647785073u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.High, "ContentDeploymentJob.Run(): Deployment job '{0}' is blocked because another job '{1}' is running along the same path", Id, contentDeploymentJob.Id);
						ReportMessage reportMessage = new ReportMessage();
						reportMessage.Time = DateTime.UtcNow;
						reportMessage.Phase = ContentDeploymentJobStatus.Cancelled.ToString();
						reportMessage.Title = Resources.GetFormattedString("CDErrorCannotStartMultipleJobsForSamePathTitle", Name);
						reportMessage.Description = Resources.GetString("CDErrorCannotStartMultipleJobsForSamePathDescription");
						reportMessage.Recommendation = Resources.GetString("CDErrorCannotStartMultipleJobsForSamePathRecommendation");
						reportMessage.Severity = MessageSeverity.Informational;
						MarkJobAsCancelled(timerJobId, reportMessage);
						return;
					}
				}
				VerifyLastImportStatus();
				if (IsJobRunning())
				{
					ULS.SendTraceWithCallStackTag(1664693046u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.Run(): cannot run an already running job. JobName='{0}'.", Name);
					throw new ContentDeploymentException(Resources.GetFormattedString("CDErrorCannotStartAlreadyRunningJob", Name));
				}
				if (LastStatus == ContentDeploymentJobStatus.ImportTimedOut)
				{
					ULS.SendTraceWithCallStackTag(1664693047u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.Run(): cannot run a timed out job. JobName='{0}'.", Name);
					throw new ContentDeploymentException(Resources.GetString("CDErrorCannotStartTimedOutJob"));
				}
				if (UpdateLastStatusCheckCancel((JobType == ContentDeploymentJobType.RemoteImport) ? ContentDeploymentJobStatus.ImportPreparing : ContentDeploymentJobStatus.Preparing, null))
				{
					MarkJobAsCancelled(timerJobId);
					return;
				}
			}
			if (runAsynchronously)
			{
				string timerJobDefinitionName = string.Format(CultureInfo.InvariantCulture, "ContentDeploymentJobDefinition: {0} {1}", new object[2]
				{
					Id,
					Guid.NewGuid()
				});
				ContentDeploymentJobDefinition contentDeploymentJobDefinition = CreateTimerJob(timerJobDefinitionName, new SPOneTimeSchedule(DateTime.Now), isRunNowJob: true);
				contentDeploymentJobDefinition.SetJobOverrideSettings(OverrideSettings);
				contentDeploymentJobDefinition.IsDisabled = false;
				contentDeploymentJobDefinition.Update();
				RefetchListItem();
				LastAsyncRunJobId = contentDeploymentJobDefinition.Id;
				UpdateJobListItem();
				RefetchListItem();
			}
			else
			{
				ExecuteJob(timerJobName, timerJobId);
			}
			ULS.SendTraceTag(1664693048u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.Run(): End. JobName='{0}'", Name);
		}
		catch (Exception ex)
		{
			if (flag)
			{
				ULS.SendTraceTag(1647933803u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.Run():  Not executing job named '{0}' since it is already running", Name);
				ContentDeploymentJobReport contentDeploymentJobReport = ContentDeploymentJobReport.CreateNew(Id);
				contentDeploymentJobReport.EndTime = DateTime.UtcNow;
				contentDeploymentJobReport.Status = GetFailedJobStatus();
				contentDeploymentJobReport.ReportType = JobReportType.Default;
				contentDeploymentJobReport.AddReportMessage(MessageSeverity.Error, contentDeploymentJobReport.EndTime, ContentDeploymentJobStatus.Preparing.ToString(), ex.Message, null, null, null);
				contentDeploymentJobReport.Update();
			}
			else
			{
				ULS.SendTraceWithCallStackTag(1664693049u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.Run(): caught exception '{0}'.", ex.ToString());
				if (IsJobRunningOrPreparing())
				{
					UpdateLastStatus(GetFailedJobStatus(), ex, delegate(ContentDeploymentJob job)
					{
						job.LastAsyncRunJobId = Guid.Empty;
					});
				}
			}
			ULSEvent.eventCmsCDJobFailed_s.Send(ex.ToString());
			throw;
		}
		finally
		{
			try
			{
				if (reportHelper != null)
				{
					if (reportHelper.Initialized)
					{
						RefetchListItem();
						LastReport.UpdateAll();
					}
					reportHelper.Dispose();
					reportHelper = null;
				}
			}
			finally
			{
				if (!flag)
				{
					lock (RunningJobsLock)
					{
						if (alreadyRunningJobs.ContainsKey(Id))
						{
							alreadyRunningJobs.Remove(Id);
						}
					}
				}
			}
			if (!runAsynchronously)
			{
				CollectSQMData();
			}
		}
	}

	private ContentDeploymentJobStatus GetFailedJobStatus()
	{
		if (IsTestRun)
		{
			return ContentDeploymentJobStatus.TestFailure;
		}
		return ContentDeploymentJobStatus.Failure;
	}

	/// <summary>Runs the <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> job.</summary>
	public void Run()
	{
		Run(runAsynchronously: false);
	}

	/// <summary>Runs the <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> job immediately and synchronously, by default.</summary>
	/// <param name="runAsynchronously">A value that determines whether to run this job synchronously or asynchronously.</param>
	public void Run(bool runAsynchronously)
	{
		Run(runAsynchronously, DateTime.MinValue, null);
	}

	/// <summary>Runs the <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> job synchronously or asynchronously and deploys changes that have been made since the specified date and time.</summary>
	/// <param name="runAsynchronously">A value that specifies whether to run this job asynchronously or synchronously.</param>
	/// <param name="deploySinceTime">A value that determines whether to deploy changes that have been made since the specified date and time.</param>
	public void Run(bool runAsynchronously, DateTime deploySinceTime)
	{
		Run(runAsynchronously, deploySinceTime, null);
	}

	public void Run(bool runAsynchronously, string sourceContentDBSnapshotName)
	{
		Run(runAsynchronously, DateTime.MinValue, sourceContentDBSnapshotName);
	}

	public void Run(bool runAsynchronously, DateTime deploySinceTime, string sourceContentDBSnapshotName)
	{
		ContentDeploymentJobOverrideSettings contentDeploymentJobOverrideSettings = null;
		if (!DateTime.MinValue.Equals(deploySinceTime))
		{
			if (deploySinceTime > LastSuccessfulDeploymentTime)
			{
				throw new ContentDeploymentException(Resources.GetFormattedString("CDErrorInvalidDeploySinceTime", LastSuccessfulDeploymentTime));
			}
			contentDeploymentJobOverrideSettings = new ContentDeploymentJobOverrideSettings();
			contentDeploymentJobOverrideSettings.ExportMethod = SPExportMethodType.ExportChanges;
			contentDeploymentJobOverrideSettings.ExportChangesSinceDate = deploySinceTime;
		}
		if (!string.IsNullOrEmpty(sourceContentDBSnapshotName))
		{
			if (contentDeploymentJobOverrideSettings == null)
			{
				contentDeploymentJobOverrideSettings = new ContentDeploymentJobOverrideSettings();
				contentDeploymentJobOverrideSettings.ExportMethod = ExportMethod;
			}
			contentDeploymentJobOverrideSettings.SourceDatabaseSnapshotName = sourceContentDBSnapshotName;
		}
		Run(runAsynchronously, contentDeploymentJobOverrideSettings);
	}

	private void Run(bool asynchronously, ContentDeploymentJobOverrideSettings overrideSettingsToUse)
	{
		OverrideSettings = overrideSettingsToUse;
		InternalRun(asynchronously, null, Guid.Empty);
	}

	/// <summary>Tests this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object synchronously.</summary>
	public void Test()
	{
		Test(runAsynchronously: false);
	}

	/// <summary>Tests this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> job asynchronously by default.</summary>
	/// <param name="runAsynchronously">Whether to run this job asynchronously or synchronously.</param>
	public void Test(bool runAsynchronously)
	{
		Test(runAsynchronously, null);
	}

	public void Test(string sourceContentDBSnapshotName)
	{
		Test(runAsynchronously: false, sourceContentDBSnapshotName);
	}

	public void Test(bool runAsynchronously, string sourceContentDBSnapshotName)
	{
		ULS.SendTraceTag(895841845u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.Test(): Begin. JobName: {0}", Name);
		ValidateStatusIsNotNewlyCreated("Test()");
		if (JobType != ContentDeploymentJobType.ServerToServer)
		{
			ULS.SendTraceWithCallStackTag(1664693089u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.Run(): cannot test this type of job. JobName='{0}', JobType='{1}'.", Name, JobType);
			throw new ContentDeploymentException(Resources.GetString("CDErrorCannotTestThisJobType"));
		}
		ContentDeploymentJobOverrideSettings contentDeploymentJobOverrideSettings = new ContentDeploymentJobOverrideSettings();
		contentDeploymentJobOverrideSettings.TestRun = true;
		contentDeploymentJobOverrideSettings.ExportMethod = ExportMethod;
		contentDeploymentJobOverrideSettings.SourceDatabaseSnapshotName = sourceContentDBSnapshotName;
		Run(runAsynchronously, contentDeploymentJobOverrideSettings);
		ULS.SendTraceTag(895841846u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.Test(): End. JobName: {0}", Name);
	}

	/// <summary>Cancels this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object.</summary>
	public void Cancel()
	{
		ULS.SendTraceWithCallStackTag(1664693090u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.Cancel(): Begin. JobName='{0}'", Name);
		RefetchListItem();
		if (IsJobRunningOrPreparing())
		{
			if (LastStatus == ContentDeploymentJobStatus.Preparing && LastAsyncRunJobId != Guid.Empty)
			{
				bool flag = false;
				SPRunningJobCollection runningJobs = Store.GetAdminWssService().RunningJobs;
				foreach (SPRunningJob item in runningJobs)
				{
					if (item.JobDefinitionId.Equals(LastAsyncRunJobId))
					{
						flag = true;
					}
				}
				if (flag)
				{
					UpdateLastStatus(ContentDeploymentJobStatus.CancelInProgress);
				}
				else
				{
					SPJobDefinitionCollection jobDefinitions = GetJobDefinitions();
					SPJobDefinition sPJobDefinition = jobDefinitions[LastAsyncRunJobId];
					if (sPJobDefinition != null)
					{
						sPJobDefinition.Delete();
					}
					UpdateLastStatus(ContentDeploymentJobStatus.Cancelled, delegate(ContentDeploymentJob job)
					{
						job.LastAsyncRunJobId = Guid.Empty;
					});
					RefetchListItem();
				}
			}
			else
			{
				UpdateLastStatus(ContentDeploymentJobStatus.CancelInProgress);
			}
		}
		ULS.SendTraceTag(1664693091u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.Cancel(): End. JobName='{0}'", Name);
	}

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object with the specified <paramref name="jobName" />.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> with the specified <paramref name="jobName" />.</returns>
	/// <param name="jobName">The <see cref="P:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob.Name" /> property of this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJob" /> object. </param>
	public static ContentDeploymentJob GetInstance(string jobName)
	{
		CmsSecurityUtilities.EnsureFarmAdministrator();
		ULS.SendTraceTag(828860262u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.GetInstance(): Begin: jobName: '{0}'", jobName);
		CommonUtilities.ConfirmNotNullOrEmpty(jobName, "jobName");
		SPWeb adminRootWeb = Store.GetAdminRootWeb();
		try
		{
			SPList cDJobsList = DeploymentFeatureHandler.GetCDJobsList(adminRootWeb);
			SPQuery camlQuery = CamlHelper.GetCamlQuery(CamlQueryHelper.OperationType.Eq, "Name", SPFieldType.Text, jobName);
			camlQuery.RowLimit = 2u;
			SPListItemCollection items = cDJobsList.GetItems(camlQuery);
			if (items.Count != 1)
			{
				ULS.SendTraceWithCallStackTag(1664693092u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.GetInstance(): jobName: '{0}'. invalid collection indexer: items.Count={1}.", jobName, items.Count);
				throw new ArgumentOutOfRangeException("jobName", Resources.GetFormattedString("CDErrorJobNotFound", jobName));
			}
			ContentDeploymentJob result = new ContentDeploymentJob(items[0], isNewlyCreated: false);
			ULS.SendTraceTag(828860263u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.GetInstance(): End: jobName: '{0}'", jobName);
			return result;
		}
		catch
		{
			adminRootWeb?.Dispose();
			throw;
		}
	}

	/// <summary>Gets the instance of the <see cref="T:Microsoft.SharePoint.Deployment.SPDeploymentObject" /> object that matches the specified <paramref name="jobId" />.</summary>
	/// <returns>The <see cref="T:Microsoft.SharePoint.Deployment.SPDeploymentObject" /> instance with the specified <paramref name="jobId" />.</returns>
	/// <param name="jobId">The identification number of this content deployment job.</param>
	public static ContentDeploymentJob GetInstance(Guid jobId)
	{
		CmsSecurityUtilities.EnsureFarmAdministrator();
		ULS.SendTraceTag(828860264u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.GetInstance(): Begin: jobId: '{0}'", jobId.ToString());
		SPWeb adminRootWeb = Store.GetAdminRootWeb();
		try
		{
			SPListItem jobListItem = GetJobListItem(adminRootWeb, jobId);
			ContentDeploymentJob result = new ContentDeploymentJob(jobListItem, isNewlyCreated: false);
			ULS.SendTraceTag(828860265u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.GetInstance(): End: jobId: '{0}'", jobId.ToString());
			return result;
		}
		catch
		{
			adminRootWeb?.Dispose();
			throw;
		}
	}

	private static SPListItem GetJobListItem(SPWeb rootWeb, Guid jobId)
	{
		SPList cDJobsList = DeploymentFeatureHandler.GetCDJobsList(rootWeb);
		SPQuery camlQuery = CamlHelper.GetCamlQuery(CamlQueryHelper.OperationType.Eq, "ItemId_Guid", SPFieldType.Guid, jobId.ToString());
		camlQuery.RowLimit = 2u;
		SPListItemCollection items = cDJobsList.GetItems(camlQuery);
		if (items.Count != 1)
		{
			ULS.SendTraceWithCallStackTag(1664693093u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Medium, "ContentDeploymentJob.GetJobListItem(): jobId: '{0}'. invalid collection indexer: items.Count={1}.", jobId, items.Count);
			throw new ArgumentOutOfRangeException("jobId", Resources.GetFormattedString("CDErrorJobNotFound", jobId));
		}
		return items[0];
	}

	/// <summary>Returns a collection of all the content deployment jobs associated with this site.</summary>
	/// <returns>A collection of all the content deployment jobs associated with this site.</returns>
	public static ContentDeploymentJobCollection GetAllJobs()
	{
		CmsSecurityUtilities.EnsureFarmAdministrator();
		ULS.SendTraceTag(895841847u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.GetAllJobs(): Begin");
		SPWeb adminRootWeb = Store.GetAdminRootWeb();
		try
		{
			DeploymentFeatureHandler.EnsureFeatureEnabled();
			SPList cDJobsList = DeploymentFeatureHandler.GetCDJobsList(adminRootWeb);
			ContentDeploymentJobCollection result = new ContentDeploymentJobCollection(cDJobsList.Items);
			ULS.SendTraceTag(895841848u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.GetAllJobs(): End");
			return result;
		}
		catch
		{
			adminRootWeb?.Dispose();
			throw;
		}
	}

	/// <summary>Gets the collection of all Quick Deploy content deployment jobs in this <see cref="T:Microsoft.SharePoint.Publishing.Administration.ContentDeploymentJobCollection" /> collection. </summary>
	/// <returns>The list of Quick Deploy content deployment jobs that are associated with this <see cref="T:Microsoft.SharePoint.SPSite" /> object.</returns>
	public static ContentDeploymentJobCollection GetAllQuickDeployJobs()
	{
		CmsSecurityUtilities.EnsureFarmAdministrator();
		ULS.SendTraceTag(895841849u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.GetAllQuickDeployJobs(): Begin");
		SPWeb adminRootWeb = Store.GetAdminRootWeb();
		try
		{
			DeploymentFeatureHandler.EnsureFeatureEnabled();
			SPList cDJobsList = DeploymentFeatureHandler.GetCDJobsList(adminRootWeb);
			SPQuery camlQuery = CamlHelper.GetCamlQuery(CamlQueryHelper.OperationType.Eq, "IsQuickDeployJob", SPFieldType.Boolean, Store.GetWssBooleanFieldValueFromBoolean(boolValue: true).ToString());
			camlQuery.RowLimit = 2000u;
			SPListItemCollection items = cDJobsList.GetItems(camlQuery);
			ContentDeploymentJobCollection result = new ContentDeploymentJobCollection(items);
			ULS.SendTraceTag(895841889u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Verbose, "ContentDeploymentJob.GetAllQuickDeployJobs(): End");
			return result;
		}
		catch
		{
			adminRootWeb?.Dispose();
			throw;
		}
	}

	private void export_Error(object sender, SPDeploymentErrorEventArgs errorEventArg)
	{
		if (errorEventArg.DeploymentObject is SPExportObject)
		{
			SPExportObject sPExportObject = errorEventArg.DeploymentObject as SPExportObject;
			if (!string.IsNullOrEmpty(sPExportObject.Url) && IsQuickDeployJob)
			{
				RemoveQuickDeployObject(sPExportObject);
			}
		}
	}

	private void import_ObjectImported(object sender, SPObjectImportedEventArgs e)
	{
		ContentDeploymentJobType jobType = JobType;
		if (jobType == ContentDeploymentJobType.RemoteImport)
		{
			if (e == null || e.Type != SPDeploymentObjectType.Web || string.Compare(e.TargetUrl, destinationRootWebUrl, StringComparison.OrdinalIgnoreCase) != 0)
			{
				return;
			}
			SiteCacheSettingsWriter.RestoreCacheSettingsOnImport(importSettingsBeingUsed.SiteUrl, savedCacheSetings);
			if (!string.IsNullOrEmpty(destinationSiteUrl))
			{
				using (VariationSettings variationSettings = VariationSettingsFactory.CreateVariationSettings(destinationSiteUrl, elevatedSite: false))
				{
					variationSettings.DisableAutoSpawnDuringDeployment(disable: true);
				}
				using SPSite site = new SPSite(destinationSiteUrl);
				SaveEnabledQuickDeployJobsForSite(site, savedQuickDeployJobs);
			}
			importObjectBeingUsed.ObjectImported -= import_ObjectImported;
		}
		else
		{
			ULS.SendTraceTag(959931703u, ULSCat.msoulscat_CMS_ContentPropagation, ULSTraceLevel.Unexpected, "ContentDeploymentJob.importexport_ObjectImported: JobName='{0}'. eventHandler has been called for an incorrect job type of '{1}'", Name, JobType.ToString());
		}
	}

	private void import_ProgressUpdated(object sender, SPDeploymentEventArgs e)
	{
		SiteCacheSettingsWriter.UpdateCacheSettingsDuringImport(importSettingsBeingUsed.SiteUrl, isImportInProgress: true);
	}
}
