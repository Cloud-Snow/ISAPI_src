using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Diagnostics;
using System.DirectoryServices.Protocols;
using System.Globalization;
using System.Net;
using System.Security;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;

namespace Microsoft.Office.Server.UserProfiles.ADImport;

internal class UserProfileADImportJob : Microsoft.Office.Server.Administration.UserProfileApplicationJob
{
	internal enum TerminationCode
	{
		Completed,
		Paused,
		FailureDuringDirsync,
		FailureDuringRetry
	}

	private const int DefaultDaysBetweenFullImports = 7;

	[Persisted]
	private long maximumFailuresPerDirSyncScan = 5000000L;

	[Persisted]
	private int maximumPayloadsPerBatch = 2000;

	[Persisted]
	private int maximumTermsPerLdapFilter = 100;

	[Persisted]
	private int ldapTimeoutSeconds = 300;

	[Persisted]
	internal int daysBetweenFullImports;

	[Persisted]
	internal DateTime lastFullImport = DateTime.MinValue;

	private static bool freshnessAlerted;

	public override string JobDisplayName => StringResourceManager.GetString("UserProfileApplication_ActiveDirectoryImportJobName");

	public override string JobDescription => StringResourceManager.GetString("UserProfileApplication_ActiveDirectoryImportJobDescription");

	public override SPSchedule DefaultSchedule
	{
		get
		{
			SPMinuteSchedule sPMinuteSchedule = new SPMinuteSchedule();
			sPMinuteSchedule.Interval = 5;
			return sPMinuteSchedule;
		}
	}

	internal bool ShouldStop
	{
		get
		{
			if (base.JobState == null)
			{
				return false;
			}
			return base.JobState.ShouldStop;
		}
	}

	public long MaximumFailuresPerDirSyncScan
	{
		get
		{
			return maximumFailuresPerDirSyncScan;
		}
		set
		{
			if (value < 1)
			{
				throw new ArgumentException("MaximumFailuresPerDirSyncScan must be at least 1");
			}
			maximumFailuresPerDirSyncScan = value;
		}
	}

	public int MaximumPayloadsPerBatch
	{
		get
		{
			return maximumPayloadsPerBatch;
		}
		set
		{
			if (value < 1)
			{
				throw new ArgumentException("MaximumPayloadsPerBatch must be at least 1");
			}
			maximumPayloadsPerBatch = value;
		}
	}

	public int MaximumTermsPerLdapFilter
	{
		get
		{
			return maximumTermsPerLdapFilter;
		}
		set
		{
			if (value < 1)
			{
				throw new ArgumentException("MaximumTermsPerLdapFilter must be at least 1");
			}
			maximumTermsPerLdapFilter = value;
		}
	}

	public int LdapTimeoutSeconds
	{
		get
		{
			return ldapTimeoutSeconds;
		}
		set
		{
			if (value < 1)
			{
				throw new ArgumentException("LdapTimeoutSeconds must be at least 1");
			}
			ldapTimeoutSeconds = value;
		}
	}

	public int DaysBetweenFullImports
	{
		get
		{
			return daysBetweenFullImports;
		}
		set
		{
			if (value < 0)
			{
				throw new ArgumentOutOfRangeException("value");
			}
			daysBetweenFullImports = value;
		}
	}

	private static bool FreshnessAlerted
	{
		get
		{
			return freshnessAlerted;
		}
		set
		{
			freshnessAlerted = value;
		}
	}

	public UserProfileADImportJob()
	{
	}

	internal UserProfileADImportJob(Microsoft.Office.Server.Administration.UserProfileApplication application)
		: base(application, "UserProfileADImportJob")
	{
	}

	internal static bool IsTimerJobRunning(Microsoft.Office.Server.Administration.UserProfileApplicationJob timerJob)
	{
		bool result = false;
		try
		{
			SPRunningJobCollection runningJobs = timerJob.Service.RunningJobs;
			foreach (SPRunningJob item in runningJobs)
			{
				if (item.JobDefinitionTitle.Equals(timerJob.Title))
				{
					switch (item.Status)
					{
					case SPRunningJobStatus.Scheduled:
					case SPRunningJobStatus.Initialized:
					case SPRunningJobStatus.Retry:
					case SPRunningJobStatus.Pausing:
						result = true;
						break;
					case SPRunningJobStatus.Succeeded:
					case SPRunningJobStatus.Failed:
					case SPRunningJobStatus.Aborted:
						break;
					}
					break;
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2406364u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "Error calling UserProfileADImportJob.IsTimerJobRunning: {0} ", ex);
		}
		return result;
	}

	internal static void CreateADImportFreshnessAlert(string alertTitle, string description)
	{
		if (!Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.ADImportAlerting) || !ServerApplication.IsSPO)
		{
			return;
		}
		string text = "ADImportFreshness";
		try
		{
			if (!FreshnessAlerted)
			{
				long num = SPOSmartMonitoring.CreateAlert(text, alertTitle, description, null, null);
				if (num == -1)
				{
					ULS.SendTraceTag(8762886u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "CreateAlert failed returning -1 [alertType={0} title={1}]", text, alertTitle);
				}
				else if (num == -2)
				{
					ULS.SendTraceTag(8762887u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "CreateAlert suppressed the alert, returned -2 [alertType={0} title={1}]", text, alertTitle);
				}
				else if (num <= 0)
				{
					ULS.SendTraceTag(8762888u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "CreateAlert returned an unexpected value [alertType={0} title={1} return={2}] exception: {2}", text, alertTitle, num);
				}
				FreshnessAlerted = true;
			}
			else
			{
				ULS.SendTraceTag(8762889u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "CreateAlert did not create an alert as one has already been generated for this instance of the job. [alertType={0} title={1}]", text, alertTitle);
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(8762890u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, string.Format(CultureInfo.InvariantCulture, "Failed to create an alert [alertType={0} title={1}] exception: {2}", new object[3]
			{
				text,
				alertTitle,
				ex.ToString()
			}));
		}
	}

	internal static void AlertIfImportTooOld(long limitInSeconds, DateTime? lastModified, string title, string description)
	{
		if (lastModified.HasValue && DateTime.UtcNow.Subtract(lastModified.Value).TotalSeconds > (double)limitInSeconds)
		{
			string text = string.Format(CultureInfo.InvariantCulture, "{0} The last completed: [ItemChangedTime={1}]", new object[2]
			{
				description,
				lastModified.Value.ToString("s", CultureInfo.InvariantCulture)
			});
			ULS.SendTraceTag(8762891u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, string.Format(CultureInfo.InvariantCulture, "[title={0}] {1}", new object[2] { title, text }));
			CreateADImportFreshnessAlert(title, text);
		}
	}

	public override void Execute()
	{
		string scenarioName = "UserProfileADImportJob_Execute";
		uint startTag = TaggingUtilities.ReserveTag(5792095u);
		uint successTag = TaggingUtilities.ReserveTag(5792096u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(5792097u);
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic);
		ULS.SendTraceTag(1083422u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileADImportJob: Begin executing.");
		Microsoft.Office.Server.Administration.UserProfileApplication upa = base.UserProfileApplication;
		if (upa != null)
		{
			if (!upa.NoILMUsed || upa.IsUpscaleILMUsed)
			{
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792098u), "UserProfileADImportJob: Invalid import flags");
				return;
			}
			if (upa.ProfileDatabase.IsReadOnly)
			{
				ULS.SendTraceTag(2115286u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileADImportJob: Profile Database is read-only, job run aborted");
				sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(5792099u), "UserProfileADImportJob: Profile Database is read-only");
				return;
			}
			if (DaysBetweenFullImports > 0 && lastFullImport < DateTime.UtcNow)
			{
				TimeSpan timeSpan = DateTime.UtcNow - lastFullImport;
				TimeSpan timeSpan2 = TimeSpan.FromDays(DaysBetweenFullImports);
				if (timeSpan > timeSpan2)
				{
					ULS.SendTraceTag(1872271u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileADImportJob: It is time to trigger a Full AD Import: more than " + DaysBetweenFullImports + " days have passed since the last full import.");
					RunWithConcurrencyRetries(delegate
					{
						lastFullImport = DateTime.UtcNow;
						Update();
					});
					upa.StartImport(fFull: true);
					ULS.SendTraceTag(1872272u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileADImportJob: Full AD Import configuration completed: the next job run will automatically trigger a full import");
					sPReliabilityMonitor.Success();
					return;
				}
			}
			bool flag = false;
			bool flag2 = false;
			Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMappingCollection userProfileADImportMappingCollection = new Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMappingCollection(upa);
			List<Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping> syncStartTimeSortedList = userProfileADImportMappingCollection.GetSyncStartTimeSortedList();
			if (syncStartTimeSortedList == null)
			{
				ULS.SendTraceTag(1872274u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileADImportJob: Abandoning ADImport job - GetSyncStartTimeSortedList returned null!");
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792129u), "UserProfileADImportJob: Abandoning ADImport job - GetSyncStartTimeSortedList returned null!");
				return;
			}
			Microsoft.Office.Server.UserProfiles.ADImport.ADImportPerfCounter.ResetCounters();
			foreach (Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping item in syncStartTimeSortedList)
			{
				long totalAdded = 0L;
				if (base.JobState.ShouldStop)
				{
					break;
				}
				if (!flag2 && (item.SyncCookie == null || item.SyncCookie.Length <= 0))
				{
					flag2 = true;
					RunWithConcurrencyRetries(delegate
					{
						lastFullImport = DateTime.UtcNow;
						Update();
					});
				}
				AlertIfImportTooOld(upa.ConfigPropertyItems.MaximumAgeOfADImportInSeconds, item.SyncEndTime, "ADImport: When starting ADImport the last time the import completed is too old.", string.Format(CultureInfo.InvariantCulture, "Importing the [DCName={0}]", new object[1] { item.DcName }));
				bool flag3 = ImportDC(item, 0, ref totalAdded);
				if (!flag3)
				{
					flag = true;
				}
				bool flag4 = true;
				if (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsSynchronizationPostProcessingOffPeakHoursEnabled() && !Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsSPO_OffPeakHours(1))
				{
					flag4 = false;
					ULS.SendTraceTag(6685344u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileADImportJob: Outside of offPeak hours not running SynchronizationPostProcessing!");
				}
				if (flag3 && flag4)
				{
					Microsoft.Office.Server.UserProfiles.ADImport.ADImportPerfCounter.SetPhase(Microsoft.Office.Server.UserProfiles.ADImport.ImportPhase.SynchronizationPostProcessing);
					upa.SynchronizationPostProcessing(fCompleteRun: false);
				}
			}
			if (!flag)
			{
				ULS.SendTraceTag(1111360u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileADImportJob: Completed Data Import.");
			}
			else
			{
				ULS.SendTraceTag(1111362u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileADImportJob: Incomplete Data Import!");
			}
			bool flag5 = true;
			if (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsSynchronizationPostProcessingOffPeakHoursEnabled() && !Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsSPO_OffPeakHours(1))
			{
				flag5 = false;
				ULS.SendTraceTag(6685345u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileADImportJob: Outside of offPeak hours not running TriggerPostSyncOperations!");
			}
			if (flag5)
			{
				Microsoft.Office.Server.UserProfiles.ADImport.ADImportPerfCounter.SetPhase(Microsoft.Office.Server.UserProfiles.ADImport.ImportPhase.PostSyncOperations);
				upa.TriggerPostSyncOperations();
			}
		}
		else
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792130u), "UserProfileADImportJob: Unable to get UserProfileApplication.");
			ULS.SendTraceTag(1083423u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileADImportJob: Unable to get UserProfileApplication.");
		}
		ULS.SendTraceTag(1083424u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileADImportJob: End executing.");
		if (upa != null)
		{
			upa.RunWithConcurrencyRetries(checked(delegate
			{
				upa.ActiveDirectoryImportFailedRetryCount++;
				if (upa.ActiveDirectoryImportFailedRetryCount > upa.ActiveDirectoryImportFailedRetryThreshold)
				{
					upa.ActiveDirectoryImportFailedRetryCount = 0;
				}
				upa.Update();
			}));
		}
		sPReliabilityMonitor.Success();
		Microsoft.Office.Server.UserProfiles.ADImport.ADImportPerfCounter.ResetCounters();
	}

	internal static LdapConnection CreateLdapConnection(Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping mapping, string dcName, NetworkCredential cred, int ldapTimeoutSeconds)
	{
		string text = dcName;
		if (mapping.UseSSL)
		{
			text += ":636";
		}
		LdapConnection ldapConnection = new LdapConnection(text);
		ldapConnection.Credential = cred;
		ldapConnection.SessionOptions.ProtocolVersion = 3;
		ldapConnection.SessionOptions.SecureSocketLayer = mapping.UseSSL;
		ldapConnection.Timeout = new TimeSpan(0, 0, ldapTimeoutSeconds);
		return ldapConnection;
	}

	internal static LdapConnection SetupLdapImportDomain(Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping mapping, Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration profileConfig, string spssPassword, NetworkCredential cred)
	{
		LdapConnection ldapConnection = CreateLdapConnection(mapping, profileConfig.PreferredDc, cred, profileConfig.TimeoutSeconds);
		try
		{
			try
			{
				profileConfig.SetImportDomain(ldapConnection, mapping.UserName, spssPassword);
			}
			catch (LdapException ex)
			{
				if (ex.ErrorCode != 81 || !profileConfig.SetNewPreferredDc())
				{
					throw;
				}
				ldapConnection.Dispose();
				ldapConnection = null;
				ldapConnection = CreateLdapConnection(mapping, profileConfig.PreferredDc, cred, profileConfig.TimeoutSeconds);
				profileConfig.SetImportDomain(ldapConnection, mapping.UserName, spssPassword);
			}
			if (string.IsNullOrEmpty(profileConfig.ImportDomain) && profileConfig.SetNewPreferredDc())
			{
				ldapConnection.Dispose();
				ldapConnection = null;
				ldapConnection = CreateLdapConnection(mapping, profileConfig.PreferredDc, cred, profileConfig.TimeoutSeconds);
			}
			return ldapConnection;
		}
		catch
		{
			ldapConnection?.Dispose();
			throw;
		}
	}

	private static string ComposeDirSyncObjectFilter(Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping mapping, Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration profileConfig)
	{
		string text = "(objectClass=user)";
		if (mapping.UseDisabledFilter)
		{
			text = "(objectClass=user)(!userAccountControl:1.2.840.113556.1.4.803:=2)";
		}
		string text2 = "(&" + text;
		if (!string.IsNullOrEmpty(mapping.Filter))
		{
			text2 = text2 + "(" + mapping.Filter + ")";
		}
		text2 += ")";
		string text3 = "(|" + text2 + "(objectClass=group)";
		if (profileConfig.IsCrossForest)
		{
			text3 += "(objectClass=contact)";
		}
		return text3 + ")";
	}

	private bool ImportDC(Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping mapping, int loopCount, ref long totalAdded)
	{
		string scenarioName = "UserProfileADImportJob_ImportDC";
		uint startTag = TaggingUtilities.ReserveTag(5792132u);
		uint successTag = TaggingUtilities.ReserveTag(5792133u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(5792134u);
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("DCName", mapping.DcName);
		checked
		{
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic, dictionary);
			Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = mapping.UserProfileApplication;
			TerminationCode terminationCode = TerminationCode.Completed;
			bool flag = true;
			bool fEventLogged = false;
			SPUserProfileADImportUsageEntry sPUserProfileADImportUsageEntry = new SPUserProfileADImportUsageEntry();
			sPUserProfileADImportUsageEntry.ImportStartTime = DateTime.UtcNow;
			sPUserProfileADImportUsageEntry.DcName = mapping.DcName;
			sPUserProfileADImportUsageEntry.NumOUs = mapping.ImportOUs.Count;
			sPUserProfileADImportUsageEntry.TerminationCode = 0;
			Stopwatch stopwatch = new Stopwatch();
			Stopwatch stopwatch2 = new Stopwatch();
			Stopwatch stopwatch3 = new Stopwatch();
			Stopwatch stopwatch4 = new Stopwatch();
			ULS.SendTraceTag(1083425u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileADImportJob:ImportDC -- Importing from DC '{0}' at RootOU '{1}' for UPA '{2}' with maximum errors '{3}', filter size '{4}' and batch size '{5}'", mapping.DcName, mapping.RootDn, userProfileApplication.Id, MaximumFailuresPerDirSyncScan, MaximumTermsPerLdapFilter, MaximumPayloadsPerBatch);
			try
			{
				using (SqlCommand sqlCommand = new SqlCommand())
				{
					string dbSchema;
					SqlSession profileDatabaseSqlSession = userProfileApplication.GetProfileDatabaseSqlSession(out dbSchema);
					sqlCommand.CommandType = CommandType.StoredProcedure;
					sqlCommand.SetCommandText(dbSchema, "profile_ADImportUpdateDCMappingStartTime");
					sqlCommand.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = mapping.DcId;
					try
					{
						profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
					}
					catch (SqlException ex)
					{
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792135u), "ImportDC: Error calling UserProfileADImportMapping.SyncCookie.set: " + ex, dictionary);
						ULS.SendTraceTag(1648856u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportMapping.SyncCookie.set: {0}.", ex);
						throw;
					}
				}
				terminationCode = TerminationCode.FailureDuringDirsync;
				Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration profileConfiguration = new Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration(mapping, mapping.RootDn, userProfileApplication);
				profileConfiguration.MaximumFailuresPerDirSyncScan = MaximumFailuresPerDirSyncScan;
				profileConfiguration.MaxPayloadsPerBatch = MaximumPayloadsPerBatch;
				profileConfiguration.MaximumTermsPerLdapFilter = MaximumTermsPerLdapFilter;
				profileConfiguration.TimeoutSeconds = LdapTimeoutSeconds;
				profileConfiguration.DCId = mapping.DcId;
				int num = mapping.UserName.IndexOf('\\');
				if (num < 0)
				{
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792136u), "ImportDC: Exception thrown ArgumentException(\"Account Credentials are not in the correct Format\")", dictionary);
					throw new ArgumentException("Account Credentials are not in the correct Format");
				}
				SecureString password;
				try
				{
					password = mapping.Password;
				}
				catch (Exception ex2)
				{
					string text = string.Format(CultureInfo.InvariantCulture, "ImportDC: An exception is thrown while decrypting the LDAP password, [DCName={0}] Exception: {1}", new object[2]
					{
						mapping.DcName,
						ex2.ToString()
					});
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792137u), text, dictionary);
					ULSEvent.eventOSrvADImportNeedToUpdateCredentials_sss.Send(mapping.DcName, mapping.RootDn, mapping.UserName);
					fEventLogged = true;
					AlertIfImportTooOld(profileConfiguration.upa.ConfigPropertyItems.MaximumAgeOfADImportAfterPasswordDecryptFailureInSeconds, mapping.SyncEndTime, "ADImport: failing to decrypt the NetworkCredential to connect to LDAP", text);
					throw;
				}
				string domain = mapping.UserName.Substring(0, num);
				string userName = mapping.UserName.Substring(num + 1);
				string text2 = SPSecureString.ToString(password);
				NetworkCredential cred = new NetworkCredential(userName, text2, domain);
				using (LdapConnection ldapConnection = SetupLdapImportDomain(mapping, profileConfiguration, text2, cred))
				{
					Stopwatch stopwatch5 = Stopwatch.StartNew();
					string text3 = ComposeDirSyncObjectFilter(mapping, profileConfiguration);
					ULS.SendTraceTag(1648857u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Computed Search Filter for ScanDirSyncChanges {0}.", text3);
					foreach (Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU importOU in mapping.ImportOUs)
					{
						if (importOU.NeedsFullImport)
						{
							if (mapping.SyncCookie != null)
							{
								Microsoft.Office.Server.UserProfiles.ADImport.DirSyncWrapper.RunFullImport(profileConfiguration, ldapConnection, importOU, text3, stopwatch, stopwatch2, sPUserProfileADImportUsageEntry, ref fEventLogged);
							}
							importOU.NeedsFullImport = false;
						}
					}
					Microsoft.Office.Server.UserProfiles.ADImport.DirSyncWrapper.ScanDirSyncChanges(profileConfiguration, ldapConnection, mapping, profileConfiguration.rootDn, text3, stopwatch, stopwatch2, sPUserProfileADImportUsageEntry, loopCount, ref fEventLogged);
					stopwatch5.Stop();
					ULS.SendTraceTag(1083426u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileADImportJob:ImportDC -- Regular DirSync scan: successes '{0}', failures '{1}', ignored '{2}', total duration '{3}', external time in Profile '{4}', external time in Directroy '{5}' (times in milliseconds)", sPUserProfileADImportUsageEntry.ImportSuccessCount, sPUserProfileADImportUsageEntry.ImportFailureCount, sPUserProfileADImportUsageEntry.ImportIgnoredCount, stopwatch5.ElapsedMilliseconds, stopwatch.ElapsedMilliseconds, stopwatch2.ElapsedMilliseconds);
				}
				terminationCode = TerminationCode.FailureDuringRetry;
				RetrySyncFailures(mapping, loopCount, profileConfiguration, cred, stopwatch3, stopwatch4, sPUserProfileADImportUsageEntry);
				GetProfileDBStatistics(userProfileApplication, sPUserProfileADImportUsageEntry);
				flag = !profileConfiguration.BailedOut;
				using SqlCommand sqlCommand2 = new SqlCommand();
				string dbSchema2;
				SqlSession profileDatabaseSqlSession2 = userProfileApplication.GetProfileDatabaseSqlSession(out dbSchema2);
				sqlCommand2.CommandType = CommandType.StoredProcedure;
				sqlCommand2.SetCommandText(dbSchema2, "profile_ADImportUpdateDCMappingEndTime");
				sqlCommand2.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = mapping.DcId;
				try
				{
					profileDatabaseSqlSession2.ExecuteNonQuery(sqlCommand2);
				}
				catch (SqlException ex3)
				{
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792138u), "ImportDC: Error calling UserProfileADImportMapping.SyncCookie.set: " + ex3, dictionary);
					ULS.SendTraceTag(1648858u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportMapping.SyncCookie.set: {0}.", ex3);
					throw;
				}
			}
			catch (Exception ex4)
			{
				flag = false;
				string text4 = sPUserProfileADImportUsageEntry.AddMessage("UserProfileADImportJob.ImportDC: exception: {0}, stack trace: {1}", ex4.ToString(), ex4.StackTrace);
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(5792139u), text4, dictionary);
				ULS.SendTraceTag(1083458u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, text4);
				if (!fEventLogged)
				{
					ULSEvent.eventOSrvADImportImportDCFailed_ssss.Send(mapping.DcName, mapping.RootDn, mapping.UserName, ex4.ToString());
				}
				sPUserProfileADImportUsageEntry.TerminationCode = (byte)terminationCode;
			}
			finally
			{
				sPUserProfileADImportUsageEntry.ImportEndTime = DateTime.UtcNow;
				sPUserProfileADImportUsageEntry.ImportTimeSpentInProfile = stopwatch.ElapsedMilliseconds;
				sPUserProfileADImportUsageEntry.ImportTimeSpentInDirectory = stopwatch2.ElapsedMilliseconds;
				sPUserProfileADImportUsageEntry.RetryTimeSpentInProfile = stopwatch3.ElapsedMilliseconds;
				sPUserProfileADImportUsageEntry.RetryTimeSpentInDirectory = stopwatch4.ElapsedMilliseconds;
				totalAdded += sPUserProfileADImportUsageEntry.ImportSuccessCount + sPUserProfileADImportUsageEntry.RetrySuccessCount;
				dictionary.Add("ImportEndTime", sPUserProfileADImportUsageEntry.ImportEndTime);
				dictionary.Add("ImportTimeSpentInProfile", sPUserProfileADImportUsageEntry.ImportTimeSpentInProfile);
				dictionary.Add("ImportTimeSpentInDirectory", sPUserProfileADImportUsageEntry.ImportTimeSpentInDirectory);
				dictionary.Add("RetryTimeSpentInProfile", sPUserProfileADImportUsageEntry.RetryTimeSpentInProfile);
				dictionary.Add("RetryTimeSpentInDirectory", sPUserProfileADImportUsageEntry.RetryTimeSpentInDirectory);
				dictionary.Add("TotalAdded", totalAdded);
				SPUsageManager local = SPUsageManager.Local;
				if (local != null && local.LoggingEnabled)
				{
					local.LogUsage(sPUserProfileADImportUsageEntry);
				}
			}
			ULS.SendTraceTag(1111363u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileADImportJob:ImportDC -- Data Import from DC '{0}' at RootOU '{1}' for UPA '{2}' is '{3}'.", mapping.DcName, mapping.RootDn, userProfileApplication.Id, flag ? "complete" : "incomplete");
			if (flag)
			{
				sPReliabilityMonitor.Success(dictionary);
			}
			return flag;
		}
	}

	private void RetrySyncFailures(Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping mapping, int loopCount, Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration profileConfig, NetworkCredential cred, Stopwatch retryTimeSpentInProfile, Stopwatch retryTimeSpentInDirectory, SPUserProfileADImportUsageEntry usage)
	{
		profileConfig.ADImportPhase = Microsoft.Office.Server.UserProfiles.ADImport.ImportPhase.Retry;
		string scenarioName = "UserProfileADImportJob_RetrySyncFailures";
		uint startTag = TaggingUtilities.ReserveTag(5792140u);
		uint successTag = TaggingUtilities.ReserveTag(5792141u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(5792142u);
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("DCName", profileConfig.dcName);
		checked
		{
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic, dictionary);
			string text = profileConfig.dcName;
			bool flag = true;
			List<string> list = new List<string>();
			while (flag)
			{
				using LdapConnection ldapConnection = CreateLdapConnection(mapping, text, cred, LdapTimeoutSeconds);
				list.Add(text);
				Stopwatch stopwatch = Stopwatch.StartNew();
				profileConfig.RetrieveFailures(profileConfig.rootDn, out var itemIdFailures);
				if (Microsoft.Office.Server.UserProfiles.ADImport.DirSyncWrapper.ScanItemChanges(profileConfig, ldapConnection, mapping, profileConfig.rootDn, itemIdFailures, retryTimeSpentInProfile, retryTimeSpentInDirectory, out var totalSuccesses, out var totalFailures, out var totalIgnored, out var _, out var redirectDC, usage, loopCount))
				{
					goto IL_0116;
				}
				ULS.SendTraceTag(1083427u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileADImportJob: Item retry LDAP request returned a redirect.  Original DC: '{0}', Redirect DC: '{1}'", text, redirectDC);
				if (!list.Contains(redirectDC))
				{
					text = redirectDC;
					continue;
				}
				ULS.SendTraceTag(1083456u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileADImportJob: Circular redirect - aborting.");
				goto IL_0116;
				IL_0116:
				flag = false;
				stopwatch.Stop();
				ULS.SendTraceTag(1083457u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileADImportJob:ImportDC -- Error Item scan: successes '{0}', failures '{1}', ignored '{2}', total duration '{3}', external time in Profile '{4}', external time in Directroy '{5}' (times in milliseconds)", totalSuccesses, totalFailures, totalIgnored, stopwatch.ElapsedMilliseconds, retryTimeSpentInProfile.ElapsedMilliseconds, retryTimeSpentInDirectory.ElapsedMilliseconds);
				usage.RetrySuccessCount += totalSuccesses;
				usage.RetryFailureCount += totalFailures;
				usage.RetryIgnoredCount += totalIgnored;
			}
			dictionary.Add("Successes", usage.RetrySuccessCount);
			dictionary.Add("Failures", usage.RetryFailureCount);
			dictionary.Add("Ignored", usage.RetryIgnoredCount);
			sPReliabilityMonitor.Success(dictionary);
		}
	}

	private static void GetProfileDBStatistics(Microsoft.Office.Server.Administration.UserProfileApplication upa, SPUserProfileADImportUsageEntry usage)
	{
		usage.TotalUsersInDB = 0L;
		usage.TotalGroupsInDB = 0L;
		usage.TotalUsersImported = 0L;
		usage.TotalGroupsImported = 0L;
		usage.NumTenants = 0L;
		checked
		{
			foreach (Microsoft.Office.Server.UserProfiles.SqlSessionSchemaPair profileDatabaseSqlSession in upa.GetProfileDatabaseSqlSessions())
			{
				using SqlCommand sqlCommand = new SqlCommand();
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.SetCommandText(profileDatabaseSqlSession.SchemaName, "profile_ADImportGetProfileStatistics");
				SqlParameter sqlParameter = sqlCommand.Parameters.Add(new SqlParameter("@userInDBCount", SqlDbType.Int));
				sqlParameter.Direction = ParameterDirection.Output;
				SqlParameter sqlParameter2 = sqlCommand.Parameters.Add(new SqlParameter("@groupInDBCount", SqlDbType.Int));
				sqlParameter2.Direction = ParameterDirection.Output;
				SqlParameter sqlParameter3 = sqlCommand.Parameters.Add(new SqlParameter("@userImportedCount", SqlDbType.Int));
				sqlParameter3.Direction = ParameterDirection.Output;
				SqlParameter sqlParameter4 = sqlCommand.Parameters.Add(new SqlParameter("@groupImportedCount", SqlDbType.Int));
				sqlParameter4.Direction = ParameterDirection.Output;
				SqlParameter sqlParameter5 = sqlCommand.Parameters.Add(new SqlParameter("@tenantCount", SqlDbType.Int));
				sqlParameter5.Direction = ParameterDirection.Output;
				try
				{
					profileDatabaseSqlSession.Session.ExecuteNonQuery(sqlCommand);
					usage.TotalUsersInDB += (int)sqlParameter.Value;
					usage.TotalGroupsInDB += (int)sqlParameter2.Value;
					usage.TotalUsersImported += (int)sqlParameter3.Value;
					usage.TotalGroupsImported += (int)sqlParameter4.Value;
					usage.NumTenants += (int)sqlParameter5.Value;
				}
				catch (SqlException ex)
				{
					ULS.SendTraceTag(1415197u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportJob.GetProfileDBStatistics: {0}.", ex);
					throw;
				}
			}
		}
	}
}
