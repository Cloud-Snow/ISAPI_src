using System;
using System.Globalization;
using System.IO;
using System.Reflection;
using System.Runtime.InteropServices;
using Microsoft.Office.Audit.Schema.SLAPI.SharePoint;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.Win32;

namespace Microsoft.SharePoint.Administration;

[Guid("1b3b9933-9aa0-465e-b27a-f63d92eb65f5")]
[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
internal sealed class SPAntivirusScanningChangeJob : SPDocumentChangeProcessingJob
{
	internal const string DefaultName = "job-antivirus-scanchange";

	private const int DefaultPermissibleProcessingStartDelayMinutes = 60;

	internal const string AntivirusScanChangeWorkerCountOverrideName = "AntivirusScanChangeWorkerCountOverride";

	internal const int MaxJobCount = 1;

	private SPMultiInstanceJobDBSelector<SPAntivirusScanningChangeJob> m_dbSelector;

	public override string DisplayName => SPResource.GetString("SPAntivirusScanningChangeJobTitle");

	public SPAntivirusScanningChangeJob()
	{
		m_dbSelector = new SPMultiInstanceJobDBSelector<SPAntivirusScanningChangeJob>(this, "job-antivirus-scanchange", "AntivirusScanChangeWorkerCountOverride", 1);
	}

	internal SPAntivirusScanningChangeJob(string name, SPWebApplication webApplication)
		: base(name, webApplication)
	{
		m_dbSelector = new SPMultiInstanceJobDBSelector<SPAntivirusScanningChangeJob>(this, "job-antivirus-scanchange", "AntivirusScanChangeWorkerCountOverride", 1);
	}

	protected override bool CanExecute(SPContentDatabase db, SPJobState jobState)
	{
		if (m_dbSelector.CanExecute(db))
		{
			return base.CanExecute(db, jobState);
		}
		return false;
	}

	protected override void OnPreCreate()
	{
		base.OnPreCreate();
		if (SPFarm.CheckFlag(ServerDebugFlags.EnableMultipleAntivirusJobInstances) || !(base.Name != "job-antivirus-scanchange"))
		{
			GetSettings(out var isDisabled, out var schedule, out var jobRuntime);
			base.IsDisabled = isDisabled;
			base.Schedule = schedule;
			base.JobRunTime = jobRuntime;
		}
	}

	internal void GetSettings(out bool isDisabled, out SPSchedule schedule, out int jobRuntime)
	{
		isDisabled = true;
		schedule = SPSchedule.FromString("hourly between 0 and 59");
		jobRuntime = 5;
		if (!SPFarm.CheckFlag(ServerDebugFlags.EnableMultipleAntivirusJobInstances) && base.Name != "job-antivirus-scanchange")
		{
			return;
		}
		SPFarmInitializationSettings initializationSettings = base.Farm.InitializationSettings;
		if (initializationSettings.ContainsKey("AntivirusSettings_SPAntivirusScanningChangeJob_IsDisabled"))
		{
			isDisabled = initializationSettings.GetValue<bool>("AntivirusSettings_SPAntivirusScanningChangeJob_IsDisabled");
			if (!isDisabled && base.Name != "job-antivirus-scanchange")
			{
				isDisabled = !m_dbSelector.CanEnableJob;
			}
			schedule = SPSchedule.FromString(string.Format(CultureInfo.InvariantCulture, "every {0} minutes", new object[1] { initializationSettings.GetValue<int>("AntivirusSettings_SPAntivirusScanningChangeJob_JobSchedule") }));
			jobRuntime = initializationSettings.GetValue<int>("AntivirusSettings_SPAntivirusScanningChangeJob_JobRunTime");
		}
	}

	protected override SPSqlCommand CreateEnumerationQuery(SPContentDatabase database, Guid siteId, Guid parentId, Guid lastDocId)
	{
		return SPStoredProceduresContent.proc_EnumChildrenForVirusScan(siteId, parentId, lastDocId, base.FetchLimit, database.WebApplication.WebService.AntivirusSettings.VendorId);
	}

	protected override SPSqlCommand CreateCurrentFileStreamQuery(SPContentDatabase database, Guid siteId, Guid docId)
	{
		return SPStoredProceduresContent.proc_EnumLevelsForVirusScan(siteId, docId, database.WebApplication.WebService.AntivirusSettings.VendorId);
	}

	protected override SPSqlCommand CreateHistoricalFileStreamQuery(Guid siteId, Guid docId, int lastHistVersion)
	{
		return SPStoredProceduresContent.proc_EnumVersionsForVirusScan(siteId, docId, lastHistVersion, base.FetchLimit);
	}

	protected override SPChangeQuery CreateChangeQuery()
	{
		SPChangeQuery sPChangeQuery = new SPChangeQuery(AllChangeObjectTypes: false, AllChangeTypes: false);
		sPChangeQuery.Item = true;
		sPChangeQuery.List = true;
		sPChangeQuery.Web = true;
		sPChangeQuery.Site = true;
		sPChangeQuery.File = true;
		sPChangeQuery.Folder = true;
		sPChangeQuery.Add = true;
		sPChangeQuery.Update = true;
		sPChangeQuery.Rename = true;
		sPChangeQuery.MoveInto = true;
		sPChangeQuery.Restore = true;
		sPChangeQuery.IgnoreStartTokenNotFoundError = true;
		sPChangeQuery.FetchLimit = base.FetchLimit;
		return sPChangeQuery;
	}

	protected override void Process(SPFileSlim doc)
	{
		using (SPAuditLog.SuppressActivityLoggingScope.Create())
		{
			using Stream stream = doc.OpenBinaryStream((OpenBinaryFlags)1027);
			if (stream != null)
			{
				CheckForZeroes("SPAntivirusScanningChangeJob", doc, stream);
			}
		}
	}

	internal override void OnError(SPContentDatabase database, Guid siteId, Guid docId, int histVersion, Exception ex)
	{
		if (IsFileNotFoundException(ex) || ex is DirectoryNotFoundException)
		{
			ULS.SendTraceTag(7971478u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Verbose, "File has been deleted before processing - [Database={0}][SiteId={1}][DocId={2}][HistVer={3}]", database.Name, siteId, docId, histVersion);
		}
		else
		{
			ULSEvent.eventWSS_ScanFailureOnFile.Send(GetType().FullName, string.Format(CultureInfo.InvariantCulture, "[Database={0}][SiteId={1}][DocId={2}][HistVer={3}]", database.Name, siteId, docId, histVersion), ex.ToString());
		}
	}

	internal override void OnError(SPContentDatabase database, Guid siteId, Guid docId, SPFileLevel level, Exception ex)
	{
		if (!IsFileNotFoundException(ex))
		{
			ULSEvent.eventWSS_ScanFailureOnFile.Send(GetType().FullName, string.Format(CultureInfo.InvariantCulture, "[Database={0}][SiteId={1}][DocId={2}][Level={3}]", database.Name, siteId, docId, level), ex.ToString());
		}
	}

	internal override void OnDocProcessingStarting(Guid siteId, Guid docId, DateTime enqueueTime)
	{
		long num = Convert.ToInt64((DateTime.UtcNow - enqueueTime).TotalMinutes);
		ULS.SendTraceTag(7464856u, ULSCat.msoulscat_WSS_Files, ULSTraceLevel.Medium, "File processed after [delay={0}][enqueueTime={1}][dequeueTime={2}]", num, enqueueTime, DateTime.UtcNow);
		ULS.PerfmonSet(PCID.SPAntivirusScanningChangeJob_ScanStartDelay, num);
		if (num > 60)
		{
			ULS.PerfmonEvent(PCID.SPDocumentChangeProcessingJob_NumScanOutOfSLA);
		}
	}

	internal static bool IsFileNotFoundException(Exception ex)
	{
		if (ex is FileNotFoundException)
		{
			return true;
		}
		if (ex is COMException ex2 && (ex2.ErrorCode == -2130247151 || ex2.ErrorCode == SPWin32ErrorHelper.HresultFromWin32(2u)))
		{
			return true;
		}
		if (ex is SPException ex3 && (ex3.ErrorCode == -2130247151 || ex3.ErrorCode == SPWin32ErrorHelper.HresultFromWin32(2u)))
		{
			return true;
		}
		return false;
	}

	internal static void CheckForZeroes(string jobName, SPFileSlim doc, Stream stm)
	{
		if (SPFarm.CheckFlag(ServerDebugFlags.DisableAllZeroesCheck) || stm.Length == 0)
		{
			return;
		}
		bool flag = true;
		while (true)
		{
			int num = stm.ReadByte();
			if (num == -1)
			{
				break;
			}
			if (num != 0)
			{
				flag = false;
				break;
			}
		}
		if (flag)
		{
			if (doc.HistVersion != 0)
			{
				ULSEvent.eventWSS_ScanAllZeroFile.Send(jobName, string.Format(CultureInfo.InvariantCulture, "[Database={0}][SiteId={1}][DocId={2}][HistVer={3}][Length={4}][Extension={5}]", doc.DatabaseName, doc.SiteId, doc.DocId, doc.HistVersion, stm.Length, Path.GetExtension(doc.ServerRelativeUrl).TrimStart('.')));
			}
			else
			{
				ULSEvent.eventWSS_ScanAllZeroFile.Send(jobName, string.Format(CultureInfo.InvariantCulture, "[Database={0}][SiteId={1}][DocId={2}][Level={3}][Length={4}][Extension={5}]", doc.DatabaseName, doc.SiteId, doc.DocId, doc.Level, stm.Length, Path.GetExtension(doc.ServerRelativeUrl).TrimStart('.')));
			}
		}
	}
}
