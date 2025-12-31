using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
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

internal class ProfileAttributeSyncJob : Microsoft.Office.Server.Administration.UserProfileApplicationJob
{
	private const int LdapTimeoutSeconds = 300;

	private const int MaxFailuresPerDC = 5;

	private const int ResultsPerPage = 1000;

	private const int MaxUpdateCount = 100;

	private bool? m_ProfileAttributeSyncJobEnabled;

	public override string JobDisplayName => StringResourceManager.GetString("UserProfileApplication_ProfileAttributeSyncJobName");

	public override string JobDescription => StringResourceManager.GetString("UserProfileApplication_ProfileAttributeSyncJobDescription");

	public override SPSchedule DefaultSchedule
	{
		get
		{
			SPMinuteSchedule sPMinuteSchedule = new SPMinuteSchedule();
			sPMinuteSchedule.Interval = 10;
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

	public bool ProfileAttributeSyncJobEnabled
	{
		get
		{
			if (!m_ProfileAttributeSyncJobEnabled.HasValue)
			{
				m_ProfileAttributeSyncJobEnabled = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.ProfileAttributeSyncJobEnabled);
				ULS.SendTraceTag(6379333u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Initialized ProfileAttributeSyncJobEnabled to {0}", m_ProfileAttributeSyncJobEnabled);
			}
			return m_ProfileAttributeSyncJobEnabled.Value;
		}
	}

	public ProfileAttributeSyncJob()
	{
	}

	internal ProfileAttributeSyncJob(Microsoft.Office.Server.Administration.UserProfileApplication application)
		: base(application, "ProfileAttributeSyncJob")
	{
	}

	public override void Execute()
	{
		if (!ProfileAttributeSyncJobEnabled)
		{
			ULS.SendTraceTag(6379334u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfileAttributeSyncJob: flight is currently off for this farm, job run aborted");
			return;
		}
		string scenarioName = "ProfileAttributeSyncJob_Execute";
		uint startTag = TaggingUtilities.ReserveTag(6379335u);
		uint successTag = TaggingUtilities.ReserveTag(6379336u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(6379337u);
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic);
		ULS.SendTraceTag(6379338u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfileAttributeSyncJob: Begin executing.");
		Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = base.UserProfileApplication;
		if (userProfileApplication == null)
		{
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6379339u), "ProfileAttributeSyncJob: Unable to get UserProfileApplication.");
			ULS.SendTraceTag(6379340u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileAttributeSyncJob: Unable to get UserProfileApplication.");
			return;
		}
		if (userProfileApplication.ProfileDatabase.IsReadOnly)
		{
			ULS.SendTraceTag(6379341u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfileAttributeSyncJob: Profile Database is read-only, job run aborted");
			sPReliabilityMonitor.ExpectedFailure(TaggingUtilities.ReserveTag(6379342u), "ProfileAttributeSyncJob: Profile Database is read-only, job run aborted");
			return;
		}
		Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMappingCollection userProfileADImportMappingCollection = new Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMappingCollection(userProfileApplication, queryAttributeSyncStatus: true);
		if (userProfileADImportMappingCollection == null)
		{
			ULS.SendTraceTag(6379343u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileAttributeSyncJob: Quitting: UserProfileADImportMappingCollection is null!");
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6379344u), "ProfileAttributeSyncJob: Quitting: UserProfileADImportMappingCollection is null!");
			return;
		}
		List<Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping> syncStartTimeSortedList = userProfileADImportMappingCollection.GetSyncStartTimeSortedList();
		if (syncStartTimeSortedList == null)
		{
			ULS.SendTraceTag(6379345u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileAttributeSyncJob: Abandoning job - GetSyncStartTimeSortedList returned null!");
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6379346u), "ProfileAttributeSyncJob: Abandoning job - GetSyncStartTimeSortedList returned null!");
			return;
		}
		foreach (Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping item in syncStartTimeSortedList)
		{
			if (base.JobState.ShouldStop)
			{
				ULS.SendTraceTag(6379347u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileAttributeSyncJob: JobState=ShouldStop, Stopping...");
				break;
			}
			ULS.SendTraceTag(6379348u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfileAttributeSyncJob: Processing UserProfileADImportMapping [DC={0}]", item.DcName);
			ProcessMapping(item);
		}
		ULS.SendTraceTag(6379349u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfileAttributeSyncJob: End executing.");
		sPReliabilityMonitor.Success();
	}

	private void ProcessMapping(Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping mapping)
	{
		if (mapping == null)
		{
			throw new ArgumentNullException("mapping");
		}
		string scenarioName = "ProfileAttributeSyncJob_ProcessMapping";
		uint startTag = TaggingUtilities.ReserveTag(6379350u);
		uint successTag = TaggingUtilities.ReserveTag(6379351u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(6379352u);
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		dictionary.Add("DCName", mapping.DcName);
		using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic, dictionary);
		try
		{
			bool flag = false;
			foreach (Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU importOU in mapping.ImportOUs)
			{
				if (SyncRequired(importOU))
				{
					flag = true;
					break;
				}
			}
			if (!flag)
			{
				ULS.SendTraceTag(6379353u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfileAttributeSyncJob:ProcessMapping -- No tenants to sync from DC '{0}' at RootOU '{1}', continuing to next DC", mapping.DcName, mapping.RootDn);
				sPReliabilityMonitor.Success();
				return;
			}
			Microsoft.Office.Server.Administration.UserProfileApplication userProfileApplication = mapping.UserProfileApplication;
			ULS.SendTraceTag(6379354u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfileAttributeSyncJob:ProcessMapping-- Syncing from DC '{0}' at RootOU '{1}' for UPA '{2}'", mapping.DcName, mapping.RootDn, userProfileApplication.Id);
			Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration profileConfiguration = new Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration(mapping, mapping.RootDn, userProfileApplication);
			profileConfiguration.TimeoutSeconds = 300;
			profileConfiguration.DCId = mapping.DcId;
			GetCredentials(mapping, dictionary, sPReliabilityMonitor, out var spssPassword, out var cred);
			using LdapConnection ldapConnection = Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportJob.SetupLdapImportDomain(mapping, profileConfiguration, spssPassword, cred);
			ULS.SendTraceTag(6379355u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfileAttributeSyncJob:ProcessMapping - ldap connection created!");
			int num = 0;
			foreach (Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU importOU2 in mapping.ImportOUs)
			{
				if (!SyncRequired(importOU2))
				{
					ULS.SendTraceTag(6379356u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ProfileAttributeSyncJob:ProcessMapping - Skipping tenant '{0}', sync not required", importOU2.OU);
					continue;
				}
				if (num >= 5)
				{
					string text = $"ProfileAttributeSyncJob:ProcessMapping - Found {num} failures, stopping processing on DC '{mapping.DcName}'";
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6379357u), text, dictionary);
					ULS.SendTraceTag(6379358u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, text);
					return;
				}
				if (SyncObjectIdsForOU(mapping, importOU2, profileConfiguration, ldapConnection))
				{
					ULS.SendTraceTag(6379359u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfileAttributeSyncJob:ProcessMapping - Object ID sync was successful.  Updating SyncStatus to 'InSync' on OU '{0}'", importOU2.OU);
					importOU2.AttributeSyncStatus = Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU.AttributeSyncState.InSync;
				}
				else
				{
					num = checked(num + 1);
					UpdateFailureSyncStatus(importOU2);
				}
			}
		}
		catch (Exception ex)
		{
			string text2 = string.Format(CultureInfo.InvariantCulture, "ProfileAttributeSyncJob.ProcessMapping: exception: {0}, stack trace: {1}", new object[2]
			{
				ex.ToString(),
				ex.StackTrace
			});
			sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6379360u), text2, dictionary);
			ULS.SendTraceTag(6379361u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, text2);
		}
		sPReliabilityMonitor.Success();
	}

	private static bool SyncRequired(Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU tenantToSync)
	{
		if (!tenantToSync.AttributeSyncStatus.HasFlag(Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU.AttributeSyncState.ObjectIDSyncRequired) && !tenantToSync.AttributeSyncStatus.HasFlag(Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU.AttributeSyncState.SyncError))
		{
			return tenantToSync.AttributeSyncStatus == Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU.AttributeSyncState.None;
		}
		return true;
	}

	private static void UpdateFailureSyncStatus(Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU importOU)
	{
		if (importOU.AttributeSyncStatus.HasFlag(Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU.AttributeSyncState.SyncError))
		{
			ULS.SendTraceTag(6379362u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileAttributeSyncJob:UpdateFailureSyncStatus - Second failure for this tenant.  Updating SyncStatus to 'SyncFailed' on OU '{0}'", importOU.OU);
			importOU.AttributeSyncStatus = Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU.AttributeSyncState.SyncFailed;
		}
		else
		{
			ULS.SendTraceTag(6379363u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ProfileAttributeSyncJob:UpdateFailureSyncStatus - Initial failure for this tenant.  Updating SyncStatus to 'SyncError' on OU '{0}'", importOU.OU);
			importOU.AttributeSyncStatus = Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU.AttributeSyncState.SyncError;
		}
	}

	private static void GetCredentials(Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping mapping, Dictionary<string, object> props, SPReliabilityMonitor monitor, out string spssPassword, out NetworkCredential cred)
	{
		if (!mapping.UserName.Contains("\\"))
		{
			monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6379392u), "ImportDC: Exception thrown ArgumentException(\"Account Credentials are not in the correct Format\")", props);
			throw new ArgumentException("Account Credentials are not in the correct Format");
		}
		SecureString password;
		try
		{
			password = mapping.Password;
		}
		catch (Exception ex)
		{
			monitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6379393u), "ImportDC:  Exception thrown: " + ex, props);
			ULSEvent.eventOSrvADImportNeedToUpdateCredentials_sss.Send(mapping.DcName, mapping.RootDn, mapping.UserName);
			throw;
		}
		string domain = mapping.UserName.Substring(0, mapping.UserName.IndexOf('\\'));
		string userName = mapping.UserName.Substring(checked(mapping.UserName.IndexOf('\\') + 1));
		spssPassword = SPSecureString.ToString(password);
		cred = new NetworkCredential(userName, spssPassword, domain);
	}

	private bool SyncObjectIdsForOU(Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping mapping, Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU importOU, Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration profileConfig, LdapConnection ldapConnection)
	{
		string scenarioName = "ProfileAttributeSyncJob_SyncObjectIdsForOU";
		uint startTag = TaggingUtilities.ReserveTag(6379394u);
		uint successTag = TaggingUtilities.ReserveTag(6379395u);
		uint unexpectedFailureTag = TaggingUtilities.ReserveTag(6379396u);
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		string empty = string.Empty;
		dictionary.Add("OU", importOU.OU);
		bool result = true;
		checked
		{
			using SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor(scenarioName, startTag, successTag, unexpectedFailureTag, SPLogType.Diagnostic, dictionary);
			ULS.SendTraceTag(6379397u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "SyncObjectIdsForOU: Processing object sync for OU '{0}'", importOU.OU);
			if (!profileConfig.upa.TryGetPartitionIDFromSynchronizationOU(importOU.OU, out var partitionId))
			{
				empty = "RunFullImport: Failed to find the tenant for OU '" + importOU.OU + "'.";
				sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8245465u), empty, dictionary);
				ULS.SendTraceTag(8245466u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, empty);
				return false;
			}
			string rootDn = profileConfig.mapping.RootDn;
			string text = importOU.OU;
			if (!text.EndsWith(rootDn, StringComparison.OrdinalIgnoreCase))
			{
				try
				{
					ULS.SendTraceTag(6379398u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SyncObjectIdsForOU: Finding the full path for OU '{0}'", importOU.OU);
					text = Microsoft.Office.Server.UserProfiles.ADImport.DirSyncWrapper.FindOUPath(ldapConnection, rootDn, text);
					if (string.IsNullOrEmpty(text))
					{
						empty = "SyncObjectIdsForOU: The OU '" + importOU.OU + "' does not exist in '" + rootDn + "'; exiting.";
						sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6379399u), empty, dictionary);
						ULS.SendTraceTag(6379400u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, empty);
						return false;
					}
					ULS.SendTraceTag(6379401u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SyncObjectIdsForOU: The full path for OU '{0}' is '{1}'.", importOU.OU, text);
				}
				catch (Exception ex)
				{
					empty = string.Concat("RunFullImport: Failed to find the full path for OU '", importOU.OU, "': '", ex, "'.");
					sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(6379402u), empty, dictionary);
					ULS.SendTraceTag(6379403u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, empty);
					return false;
				}
			}
			CreateSearchRequest(ldapConnection, text, out var request, out var pageRequest);
			bool flag = true;
			int num = 0;
			int num2 = 0;
			Dictionary<Guid, Guid> dictionary2 = new Dictionary<Guid, Guid>();
			try
			{
				while (flag)
				{
					SearchResponse searchResponse = (searchResponse = (SearchResponse)ldapConnection.SendRequest(request));
					num++;
					if (!ValidateSearchResponse(searchResponse, ldapConnection, rootDn, num))
					{
						return false;
					}
					try
					{
						if (searchResponse != null && searchResponse.Entries != null && searchResponse.Entries.Count > 0)
						{
							ULS.SendTraceTag(6379404u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "SyncObjectIdsForOU: Got searchResponse with '{0}' entries, on page '{1}'", searchResponse.Entries.Count.ToString(CultureInfo.InvariantCulture), num.ToString(CultureInfo.InvariantCulture));
							foreach (SearchResultEntry entry in searchResponse.Entries)
							{
								num2++;
								ULS.SendTraceTag(6379405u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SyncObjectIdsForOU: SearchResponse Entry Index: {0}, DistinguishedName '{1}'.", searchResponse.Entries.IndexOf(entry), entry.DistinguishedName);
								AddUserObjectIdMapping(dictionary2, entry);
								if (dictionary2.Count > 100)
								{
									if (!BulkUpdateUserObjectIds(mapping, importOU, dictionary2, partitionId))
									{
										result = false;
									}
									dictionary2.Clear();
								}
							}
							ULS.SendTraceTag(6379406u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "SyncObjectIdsForOU: Finished processing page '{0}' of searchResponse with '{1} items. Total items processed so far '{2}'", num.ToString(CultureInfo.InvariantCulture), searchResponse.Entries.Count.ToString(CultureInfo.InvariantCulture), num2.ToString(CultureInfo.InvariantCulture));
						}
					}
					catch (Exception ex2)
					{
						ULS.SendTraceTag(6379407u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "SyncObjectIdsForOU: Exception while processing page '{0}': {1}", num, ex2.ToString());
						return false;
					}
					Type typeFromHandle = typeof(PageResultResponseControl);
					DirectoryControl directoryControl = null;
					DirectoryControl[] controls = searchResponse.Controls;
					foreach (DirectoryControl directoryControl2 in controls)
					{
						if (directoryControl2.GetType() == typeFromHandle)
						{
							directoryControl = directoryControl2;
							break;
						}
					}
					if (directoryControl == null)
					{
						ULS.SendTraceTag(6379408u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "SyncObjectIdsForOU: Search response did not contain PageResultResponseControl: page {0}, LdapServer '{1}', rootDn '{2}'", num.ToString(CultureInfo.InvariantCulture), ((LdapDirectoryIdentifier)ldapConnection.Directory).Servers[0], rootDn);
						return false;
					}
					byte[] cookie = ((PageResultResponseControl)directoryControl).Cookie;
					flag = cookie.Length != 0;
					pageRequest.Cookie = cookie;
					ULS.SendTraceTag(6379409u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SyncObjectIdsForOU: Done processing searchResponse for page '{0}', bMoreData is '{1}'", num.ToString(CultureInfo.InvariantCulture), flag.ToString());
				}
				if (dictionary2.Count > 0)
				{
					if (!BulkUpdateUserObjectIds(mapping, importOU, dictionary2, partitionId))
					{
						result = false;
					}
					dictionary2.Clear();
				}
			}
			catch (Exception ex3)
			{
				ULS.SendTraceTag(6379410u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Monitorable, "SyncObjectIdsForOU: Exception in user object id sync job scan loop, terminating further processing of this tenant: '{0}'", ex3.ToString());
				return false;
			}
			return result;
		}
	}

	private static void CreateSearchRequest(LdapConnection ldapConnection, string rootOU, out SearchRequest request, out PageResultRequestControl pageRequest)
	{
		string text = "(objectClass=user)";
		string[] attributeList = new string[2] { "msOnline-ObjectID", "objectGuid" };
		request = new SearchRequest(rootOU, text, SearchScope.Subtree, attributeList);
		ExtendedDNControl control = new ExtendedDNControl(ExtendedDNFlag.StandardString);
		request.Controls.Add(control);
		pageRequest = new PageResultRequestControl(1000);
		request.Controls.Add(pageRequest);
		ULS.SendTraceTag(6379411u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "SyncObjectIdsForOU: Created Paged Request Control and Request with LdapServer '{0}', rootOU '{1}', filter '{2}'", ((LdapDirectoryIdentifier)ldapConnection.Directory).Servers[0], rootOU, text);
	}

	private static bool ValidateSearchResponse(SearchResponse searchResponse, LdapConnection ldapConnection, string rootDn, int currentPageNum)
	{
		if (searchResponse == null)
		{
			ULS.SendTraceTag(6379412u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "ValidateSearchResponse: AD request returned null response: page {0}, LdapServer '{1}', rootDn '{2}'", currentPageNum.ToString(CultureInfo.InvariantCulture), ((LdapDirectoryIdentifier)ldapConnection.Directory).Servers[0], rootDn);
			return false;
		}
		if (searchResponse.Entries == null)
		{
			ULS.SendTraceTag(6379413u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "ValidateSearchResponse: AD request returned null Entries: page {0}, LdapServer '{1}', rootDn '{2}'", currentPageNum.ToString(CultureInfo.InvariantCulture), ((LdapDirectoryIdentifier)ldapConnection.Directory).Servers[0], rootDn);
			return false;
		}
		if (searchResponse.Controls == null)
		{
			ULS.SendTraceTag(6379414u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "ValidateSearchResponse: Dirsync request returned null Controls: page {0}, LdapServer '{1}', rootDn '{2}'", currentPageNum.ToString(CultureInfo.InvariantCulture), ((LdapDirectoryIdentifier)ldapConnection.Directory).Servers[0], rootDn);
			return false;
		}
		if (searchResponse.ResultCode != ResultCode.Success)
		{
			ULS.SendTraceTag(6379415u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "ValidateSearchResponse: Dirsync request returned error code: page {0}, LdapServer '{1}', rootDn '{2}', result '{3}'", currentPageNum.ToString(CultureInfo.InvariantCulture), ((LdapDirectoryIdentifier)ldapConnection.Directory).Servers[0], rootDn, searchResponse.ResultCode.ToString());
			return false;
		}
		return true;
	}

	private static bool BulkUpdateUserObjectIds(Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping mapping, Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU importOU, Dictionary<Guid, Guid> userObjectIdMap, Guid partitionId)
	{
		using (DataTable dataTable = new DataTable("tvpObjectIDs"))
		{
			dataTable.Locale = CultureInfo.InvariantCulture;
			dataTable.Columns.Add(new DataColumn
			{
				DataType = Type.GetType("System.String"),
				ColumnName = "UserDN",
				ReadOnly = true
			});
			dataTable.Columns.Add(new DataColumn
			{
				DataType = Type.GetType("System.Guid"),
				ColumnName = "MsoObjectId",
				ReadOnly = true
			});
			foreach (KeyValuePair<Guid, Guid> item in userObjectIdMap)
			{
				dataTable.Rows.Add(item.Key, item.Value);
			}
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = mapping.UserProfileApplication.GetProfileDatabaseSqlSession(partitionId, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_PopulateObjectIds");
			SqlParameter sqlParameter = sqlCommand.Parameters.Add("@UserObjectIds", SqlDbType.Structured);
			sqlParameter.Value = dataTable;
			sqlParameter.TypeName = string.Format(CultureInfo.InvariantCulture, "[{0}].[tvpObjectIDs]", new object[1] { dbSchema });
			SqlParameter sqlParameter2 = sqlCommand.Parameters.Add("@PartitionId", SqlDbType.UniqueIdentifier);
			sqlParameter2.Value = partitionId;
			try
			{
				profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(6379416u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileAttributeSyncJob.BulkUpdateUserObjectIds: Failed to process searchResponse user updates with '{0}' items, OU:'{1}', Exception:{2}", userObjectIdMap.Count.ToString(CultureInfo.InvariantCulture), importOU.OU, ex.ToString());
				return false;
			}
		}
		ULS.SendTraceTag(6379417u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "SyncObjectIdsForOU: Successfully processed user updates with '{0}' items, OU:'{1}'", userObjectIdMap.Count.ToString(CultureInfo.InvariantCulture), importOU.OU);
		return true;
	}

	private static void AddUserObjectIdMapping(Dictionary<Guid, Guid> userObjectIdMap, SearchResultEntry entry)
	{
		Guid key = Guid.Empty;
		Guid value = Guid.Empty;
		if (Microsoft.Office.Server.UserProfiles.DS.TryGetBinaryAttributeValue(entry, "objectGuid", out var value2, ignoreEmptyValue: true))
		{
			key = new Guid(value2);
		}
		if (Microsoft.Office.Server.UserProfiles.DS.TryGetBinaryAttributeValue(entry, "msOnline-ObjectID", out value2, ignoreEmptyValue: true))
		{
			value = new Guid(value2);
		}
		userObjectIdMap.Add(key, value);
	}
}
