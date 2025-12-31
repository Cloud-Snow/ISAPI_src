using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.DirectoryServices.Protocols;
using System.Globalization;
using System.Threading;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles.ManagementAgent;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Flighting;

namespace Microsoft.Office.Server.UserProfiles.ADImport;

internal class ProfileChangeBatch
{
	private Microsoft.Office.Server.UserProfiles.ManagementAgent.ProfileImportExportDirect profileImportExportClient;

	private static volatile Dictionary<string, Microsoft.Office.Server.UserProfiles.ManagementAgent.ProfileImportExportDirect> m_ProfileImportExportClients;

	private static object m_syncClient = new object();

	private static volatile Dictionary<string, long> m_ProfileImportExportIds;

	private static object m_syncId = new object();

	private List<ProfileChangeData> profileChangeDataList = new List<ProfileChangeData>();

	internal object m_syncBatch = new object();

	internal string TenantDN { get; private set; }

	internal string ProfileServiceEndPoint { get; private set; }

	internal long ImportExportId { get; private set; }

	internal int MaxPayloadsPerBatch { get; private set; }

	internal int MaxBufferSize { get; private set; }

	internal int MaxReceiveBufferSize { get; private set; }

	internal int TimeoutSeconds { get; private set; }

	internal int DelaySecondsBetweenRetries { get; private set; }

	internal int MaxProfileRetryCount { get; private set; }

	internal DateTime? BatchLastModified { get; private set; }

	internal static Microsoft.Office.Server.UserProfiles.ManagementAgent.ProfileImportExportDirect CreateProfileImportExportClient(string profileServiceEndPoint, int timeoutSeconds, Stopwatch externalTimeSpent)
	{
		lock (m_syncClient)
		{
			if (m_ProfileImportExportClients == null)
			{
				m_ProfileImportExportClients = new Dictionary<string, Microsoft.Office.Server.UserProfiles.ManagementAgent.ProfileImportExportDirect>();
			}
			if (m_ProfileImportExportClients.ContainsKey(profileServiceEndPoint))
			{
				ULS.SendTraceTag(1083351u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "CreateProfileImportExportClient: Returning existing open connection for ProfileServiceEndPoint {0}.", profileServiceEndPoint);
				return m_ProfileImportExportClients[profileServiceEndPoint];
			}
			externalTimeSpent.Start();
			Microsoft.Office.Server.UserProfiles.ManagementAgent.ProfileImportExportDirect profileImportExportDirect = new Microsoft.Office.Server.UserProfiles.ManagementAgent.ProfileImportExportDirect(new Uri(profileServiceEndPoint));
			ULS.SendTraceTag(1083353u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "CreateProfileImportExportClient: Successfully created Service Reference client for ProfileServiceEndPoint {0}, MaxBufferSize {1}, MaxReceiveBufferSize {2}, TimeoutSeconds {3}.", profileServiceEndPoint, timeoutSeconds);
			externalTimeSpent.Stop();
			m_ProfileImportExportClients.Add(profileServiceEndPoint, profileImportExportDirect);
			return profileImportExportDirect;
		}
	}

	private Microsoft.Office.Server.UserProfiles.ManagementAgent.ProfileImportExportDirect CreateProfileImportExportClient(Stopwatch externalTimeSpent)
	{
		return CreateProfileImportExportClient(ProfileServiceEndPoint, TimeoutSeconds, externalTimeSpent);
	}

	internal static void FlushProfileImportExportClients()
	{
		lock (m_syncClient)
		{
			if (m_ProfileImportExportClients == null)
			{
				return;
			}
			ULS.SendTraceTag(1083354u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "FlushProfileImportExportClients: Clearing all {0} saved ProfileImportExportClient connections.", m_ProfileImportExportClients.Values.Count);
			foreach (Microsoft.Office.Server.UserProfiles.ManagementAgent.ProfileImportExportDirect value in m_ProfileImportExportClients.Values)
			{
				value.Dispose();
			}
			m_ProfileImportExportClients.Clear();
		}
	}

	private long CreateProfileImportExportId(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration serverConfig, Stopwatch externalTimeSpent)
	{
		int num = 1;
		checked
		{
			lock (m_syncId)
			{
				if (m_ProfileImportExportIds == null)
				{
					m_ProfileImportExportIds = new Dictionary<string, long>();
				}
				if (m_ProfileImportExportIds.ContainsKey(ProfileServiceEndPoint))
				{
					ULS.SendTraceTag(1083356u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "CreateProfileImportExportId: Returning existing ImportExportId for ProfileServiceEndPoint {0}.", ProfileServiceEndPoint);
					return m_ProfileImportExportIds[ProfileServiceEndPoint];
				}
				long num2 = -1L;
				while (num-- > 0)
				{
					ULS.SendTraceTag(1083357u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "CreateProfileImportExportId: Calling InitializeProfileImportExportProcess for end point '{0}'.", ProfileServiceEndPoint);
					try
					{
						externalTimeSpent.Start();
						ULS.CorrelationStart(ULS.CorrelationGet());
						num2 = profileImportExportClient.InitializeProfileImportExportProcess();
						ULS.CorrelationEnd();
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(1083358u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "CreateProfileImportExportId: Could not InitializeProfileImportExportProcess for end point '{0}', retries left '{1}': Exception {2}", ProfileServiceEndPoint, num, ex);
						if (num <= 0)
						{
							ULSEvent.eventOSrvADImportCreateProfileImportExportIdFailed.Send(ProfileServiceEndPoint, num.ToString(), ex.ToString());
							throw;
						}
						Thread.Sleep(DelaySecondsBetweenRetries * 1000);
						continue;
					}
					finally
					{
						externalTimeSpent.Stop();
					}
					break;
				}
				m_ProfileImportExportIds.Add(ProfileServiceEndPoint, num2);
				ULS.SendTraceTag(1083359u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "CreateProfileImportExportId: Added importExportId '{0}' for end point '{1}'.", num2, ProfileServiceEndPoint);
				return num2;
			}
		}
	}

	private void FlushProfileImportExportId(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration serverConfig, string profileServiceEndPoint, Stopwatch externalTimeSpent)
	{
		int num = 1;
		if (string.IsNullOrEmpty(profileServiceEndPoint))
		{
			return;
		}
		checked
		{
			lock (m_syncId)
			{
				if (m_ProfileImportExportIds == null)
				{
					return;
				}
				if (m_ProfileImportExportIds.TryGetValue(profileServiceEndPoint, out var value))
				{
					while (num-- > 0)
					{
						ULS.SendTraceTag(1083360u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "FlushProfileImportExportId: Calling FinalizeProfileImportExportProcess for importExportId '{0}' for end point '{1}'.", value, profileServiceEndPoint);
						externalTimeSpent.Start();
						try
						{
							ULS.CorrelationStart(ULS.CorrelationGet());
							profileImportExportClient.FinalizeProfileImportExportProcess(value);
							ULS.CorrelationEnd();
						}
						catch (Exception ex)
						{
							ULS.SendTraceTag(1083361u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "FlushProfileImportExportId: Could not FinalizeProfileImportExportProcess for end point '{0}', retries left '{1}': Exception {2}", ProfileServiceEndPoint, num, ex);
							if (num <= 0)
							{
								throw;
							}
							Thread.Sleep(DelaySecondsBetweenRetries * 1000);
							continue;
						}
						finally
						{
							externalTimeSpent.Stop();
						}
						break;
					}
					m_ProfileImportExportIds.Remove(profileServiceEndPoint);
					ULS.SendTraceTag(1083362u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "FlushProfileImportExportId: Removed importExportId '{0}' for end point '{1}'.", value, profileServiceEndPoint);
				}
				else
				{
					ULS.SendTraceTag(1083363u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "FlushProfileImportExportId: Already flushed importExportId for end point '{0}'.", profileServiceEndPoint);
				}
			}
		}
	}

	private void ClearBatch()
	{
		BatchLastModified = null;
		profileChangeDataList.Clear();
	}

	internal ProfileChangeBatch(string tenantDN, string profileServiceEndPoint, int maxPayloadsPerBatch, int maxBufferSize, int maxReceiveBufferSize, int timeoutSeconds, int delaySecondsBetweenRetries, int maxProfileRetryCount)
	{
		if (string.IsNullOrEmpty(tenantDN))
		{
			throw new ArgumentNullException("tenantDN");
		}
		TenantDN = tenantDN;
		ProfileServiceEndPoint = profileServiceEndPoint;
		ImportExportId = -1L;
		MaxPayloadsPerBatch = maxPayloadsPerBatch;
		MaxBufferSize = maxBufferSize;
		MaxReceiveBufferSize = maxReceiveBufferSize;
		TimeoutSeconds = timeoutSeconds;
		DelaySecondsBetweenRetries = delaySecondsBetweenRetries;
		MaxProfileRetryCount = maxProfileRetryCount;
	}

	internal ProfileChangeBatch(string tenantDN, string profileServiceEndPoint)
		: this(tenantDN, profileServiceEndPoint, 2000, 4194304, 4194304, 300, 30, 3)
	{
	}

	internal ProfileChangeBatch(string tenantDN, string profileServiceEndPoint, Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration profileConfig)
		: this(tenantDN, profileServiceEndPoint, Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration.GetMaxPayloadsPerBatch(profileConfig), Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration.GetMaxBufferSize(profileConfig), Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration.GetMaxReceiveBufferSize(profileConfig), Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration.GetTimeoutSeconds(profileConfig), Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration.GetDelaySecondsBetweenRetries(profileConfig), Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration.GetMaxProfileRetryCount(profileConfig))
	{
	}

	internal void SetProfileServiceEndPoint(string protocolPrefix, string hostname, int port, Guid applicationId)
	{
		if (applicationId == Guid.Empty)
		{
			ProfileServiceEndPoint = protocolPrefix + hostname + ":" + port + "/_vti_bin/profileimportexportservice.asmx";
		}
		else
		{
			ProfileServiceEndPoint = protocolPrefix + hostname + ":" + port + "/_vti_bin/profileimportexportservice.asmx?ApplicationID=" + HttpUtility.UrlPathEncode(applicationId.ToString());
		}
	}

	internal void SetImportExportId(long importExportId)
	{
		lock (m_syncBatch)
		{
			ImportExportId = importExportId;
		}
	}

	internal void SetEarliestLastModifiedForBatch(Microsoft.Office.Server.UserProfiles.ADImport.Provisioner item, ProfileChangeData itemData)
	{
		Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration profileConfiguration = item.ServerConfig as Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration;
		DateTime? dateTime = null;
		checked
		{
			if (item.Item.LastModified.HasValue)
			{
				dateTime = item.Item.LastModified;
			}
			else if (!BatchLastModified.HasValue && profileConfiguration != null && (long)DateTime.UtcNow.Subtract(profileConfiguration.LastModifiedTimeCollection).TotalSeconds > profileConfiguration.DelayBetweenLastModifiedCollectionSeconds)
			{
				dateTime = Microsoft.Office.Server.UserProfiles.ADImport.DirSyncWrapper.GetItemLastModificationDate(item.LdapConnection, profileConfiguration.RootDn, itemData.ObjectGuid);
				profileConfiguration.LastModifiedTimeCollection = DateTime.UtcNow;
			}
			if (dateTime.HasValue && (!BatchLastModified.HasValue || dateTime < BatchLastModified))
			{
				BatchLastModified = dateTime;
				Microsoft.Office.Server.UserProfiles.ADImport.ADImportPerfCounter.SetAgeOfChange((long)DateTime.UtcNow.Subtract(dateTime.Value).TotalSeconds);
				if (profileConfiguration != null && Microsoft.Office.Server.UserProfiles.ADImport.ImportPhase.Incremental == profileConfiguration.ADImportPhase)
				{
					Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportJob.AlertIfImportTooOld(profileConfiguration.upa.ConfigPropertyItems.MaximumAgeOfADImportItemInSeconds, dateTime, "ADImport: The object being imported has a last modify that is too old.", string.Format(CultureInfo.CurrentCulture, "The item [type={0}] being imported [IsDeleted={1}] from Tenant [TenantDN={2}] item [DN={3}] [ObjectGuid={4}]", item.Item.ItemType.ToString(CultureInfo.InvariantCulture), item.Item.IsDeleted, item.Item.TenantDN, item.Item.ItemDN, item.Item.ObjectGuid.ToString()));
				}
			}
		}
	}

	internal bool AddProfileChangeData(Microsoft.Office.Server.UserProfiles.ADImport.Provisioner item, ProfileChangeData itemData)
	{
		if (Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.ADImportCalculateLastModifyAge) && ServerApplication.IsSPO)
		{
			SetEarliestLastModifiedForBatch(item, itemData);
		}
		return AddProfileChangeData(itemData);
	}

	internal bool AddProfileChangeData(ProfileChangeData itemData)
	{
		lock (m_syncBatch)
		{
			if (profileChangeDataList.Count >= MaxPayloadsPerBatch)
			{
				ULS.SendTraceTag(1083392u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "AddProfileChangeData: Could not add ProfileChangeData for '{0}' to curernt batch. Must retry after SendCurrentBatch.", itemData.DistinguishedName);
				return false;
			}
			profileChangeDataList.Add(itemData);
			return true;
		}
	}

	private long StartBatchSeries(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration serverConfig, LdapConnection ldapConnection, string profileServiceEndPoint, Stopwatch externalTimeSpent)
	{
		ULS.SendTraceTag(1083393u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "StartBatchSeries: Starting new batch series for Tenant '{0}' (incoming endpoint = '{1}').", TenantDN, profileServiceEndPoint);
		lock (m_syncBatch)
		{
			if (string.IsNullOrEmpty(ProfileServiceEndPoint))
			{
				ProfileServiceEndPoint = profileServiceEndPoint;
			}
			if (string.IsNullOrEmpty(ProfileServiceEndPoint))
			{
				ULS.SendTraceTag(1083394u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "StartBatchSeries: Finding ProfileServiceEndPoint for Tenant '{0}' by calling Grid Manager.", TenantDN);
				externalTimeSpent.Start();
				List<string> profileServiceHostNames = Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration.GetProfileServiceHostNames(serverConfig, ldapConnection, TenantDN);
				if (profileServiceHostNames == null || profileServiceHostNames.Count <= 0)
				{
					throw new ADImportInvalidOperationException("StartBatchSeries: no ProfileServiceEndPoint for Tenant '" + TenantDN + "'");
				}
				string profileServiceProtocolPrefix = Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration.GetProfileServiceProtocolPrefix(serverConfig);
				int profileServicePort = Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration.GetProfileServicePort(serverConfig, ldapConnection, TenantDN);
				Guid profileServiceApplicationId = Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration.GetProfileServiceApplicationId(serverConfig, ldapConnection, TenantDN);
				externalTimeSpent.Stop();
				SetProfileServiceEndPoint(profileServiceProtocolPrefix, profileServiceHostNames[0], profileServicePort, profileServiceApplicationId);
			}
			if (string.IsNullOrEmpty(ProfileServiceEndPoint))
			{
				throw new ADImportInvalidOperationException("StartBatchSeries: ProfileServiceEndPoint was empty for Tenant '" + TenantDN + "'");
			}
			if (profileImportExportClient == null)
			{
				ULS.SendTraceTag(1083395u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "StartBatchSeries: Creating CreateProfileImportExportClient for Tenant '{0}' at host '{1}'.", TenantDN, ProfileServiceEndPoint);
				profileImportExportClient = CreateProfileImportExportClient(externalTimeSpent);
			}
			if (ImportExportId == -1)
			{
				ULS.SendTraceTag(1083396u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "StartBatchSeries: Finding ImportExportId to start batch series for Tenant '{0}'.", TenantDN);
				ImportExportId = CreateProfileImportExportId(serverConfig, externalTimeSpent);
			}
			return ImportExportId;
		}
	}

	internal long SendCurrentBatch(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration serverConfig, LdapConnection ldapConnection, Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping adMapping, out List<Guid> itemIdSuccesses, out Dictionary<Guid, string> itemIdFailures, Stopwatch externalTimeSpent, out int countAdds, out int countDeletes, out int countUpdates)
	{
		itemIdSuccesses = new List<Guid>();
		itemIdFailures = new Dictionary<Guid, string>();
		countAdds = 0;
		countDeletes = 0;
		countUpdates = 0;
		int num = 1;
		Dictionary<string, object> dictionary = new Dictionary<string, object>();
		checked
		{
			if (BatchLastModified.HasValue)
			{
				dictionary.Add("age", (long)DateTime.UtcNow.Subtract(BatchLastModified.Value).TotalSeconds);
			}
			dictionary.Add("TenantDN", TenantDN);
			ProfileChangeData[] array = null;
			lock (m_syncBatch)
			{
				if (string.IsNullOrEmpty(ProfileServiceEndPoint) || ImportExportId == -1 || profileImportExportClient == null)
				{
					StartBatchSeries(serverConfig, ldapConnection, null, externalTimeSpent);
				}
				if (profileChangeDataList.Count <= 0)
				{
					return ImportExportId;
				}
				array = profileChangeDataList.ToArray();
				ClearBatch();
			}
			if (serverConfig is Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration profileConfiguration)
			{
				dictionary.Add("adimportphase", profileConfiguration.ADImportPhase.ToString());
			}
			using (SPReliabilityMonitor sPReliabilityMonitor = new SPReliabilityMonitor("UserProfileADImportJob_Freshness", TaggingUtilities.ReserveTag(8762881u), TaggingUtilities.ReserveTag(8762882u), TaggingUtilities.ReserveTag(8762883u), SPLogType.Diagnostic, dictionary))
			{
				while (num-- > 0)
				{
					try
					{
						ULS.SendTraceTag(1083397u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "SendCurrentBatch: Sending '{0}' changes for Tenant '{1}' by calling UpdateWithProfileChangeData on host '{2}' with ImportExportId '{3}'.", array.Length, TenantDN, ProfileServiceEndPoint, ImportExportId);
						externalTimeSpent.Start();
						bool flag = true;
						ULS.CorrelationStart(ULS.CorrelationGet());
						flag = profileImportExportClient.UpdateWithProfileChangeData(ImportExportId, array);
						ULS.CorrelationEnd();
						externalTimeSpent.Stop();
						if (flag)
						{
							List<Guid> lastAddedItems = new List<Guid>();
							Dictionary<Guid, string> lastFailedItems = new Dictionary<Guid, string>();
							int countAdds2 = 0;
							int countDeletes2 = 0;
							int countUpdates2 = 0;
							ULS.SendTraceTag(1083398u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "SendCurrentBatch: UpdateWithProfileChangeData succeeded for Tenant '{0}' at host '{1}'.", TenantDN, ProfileServiceEndPoint);
							adMapping.GetProfileExportItems(out lastAddedItems, out lastFailedItems, out countAdds2, out countDeletes2, out countUpdates2);
							countAdds += countAdds2;
							countDeletes += countDeletes2;
							countUpdates += countUpdates2;
							if (lastAddedItems != null)
							{
								itemIdSuccesses.AddRange(lastAddedItems);
								Microsoft.Office.Server.UserProfiles.ADImport.ADImportPerfCounter.IncrementSuccessesBy(itemIdSuccesses.Count);
								dictionary.Add("successes", itemIdSuccesses.Count.ToString(CultureInfo.InvariantCulture));
							}
							if (lastFailedItems != null)
							{
								foreach (KeyValuePair<Guid, string> item in lastFailedItems)
								{
									itemIdFailures.Add(item.Key, item.Value);
								}
								Microsoft.Office.Server.UserProfiles.ADImport.ADImportPerfCounter.IncrementFailuresBy(itemIdFailures.Count);
								dictionary.Add("failures", itemIdFailures.Count.ToString(CultureInfo.InvariantCulture));
							}
							adMapping.RemoveProfileExportItems();
							Microsoft.Office.Server.UserProfiles.ADImport.ADImportPerfCounter.IncrementAddsInBatchBy(countAdds);
							Microsoft.Office.Server.UserProfiles.ADImport.ADImportPerfCounter.IncrementDeletesInBatchBy(countDeletes);
							Microsoft.Office.Server.UserProfiles.ADImport.ADImportPerfCounter.IncrementUpdatesInBatchBy(countUpdates);
							dictionary.Add("adds", countAdds.ToString(CultureInfo.InvariantCulture));
							dictionary.Add("deletes", countDeletes.ToString(CultureInfo.InvariantCulture));
							dictionary.Add("updates", countUpdates.ToString(CultureInfo.InvariantCulture));
							dictionary.Add("batchretrycount", num.ToString(CultureInfo.InvariantCulture));
							sPReliabilityMonitor.Success(dictionary);
						}
						else
						{
							ULS.SendTraceTag(1083399u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "SendCurrentBatch: UpdateWithProfileChangeData failed for Tenant '{0}' at host '{1}'.", TenantDN, ProfileServiceEndPoint);
							ProfileChangeData[] array2 = array;
							foreach (ProfileChangeData profileChangeData in array2)
							{
								itemIdFailures.Add(profileChangeData.ObjectGuid, string.Empty);
							}
							dictionary.Add("failures", itemIdFailures.Count.ToString(CultureInfo.InvariantCulture));
							dictionary.Add("batchretrycount", num.ToString(CultureInfo.InvariantCulture));
							sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8762884u), "UserProfileADImportJob_Freshness UpdateWithProfileChangeData failed.", dictionary);
						}
					}
					catch (Exception ex)
					{
						string text = string.Format(CultureInfo.InvariantCulture, "SendCurrentBatch: Could not UpdateWithProfileChangeData for end point '{0}', Tenant '{1}', retries left '{2}': Exception {3}", ProfileServiceEndPoint, TenantDN, num, ex.ToString());
						ULS.SendTraceTag(1083400u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, text);
						if (num <= 0)
						{
							ProfileChangeData[] array3 = array;
							foreach (ProfileChangeData profileChangeData2 in array3)
							{
								itemIdFailures.Add(profileChangeData2.ObjectGuid, ex.ToString());
								ULS.SendTraceTag(2127184u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Unexpected, "   SendCurrentBatch: Critical failure to process entry with objectGuid='{0}', DN='{1}': must ForceImportItem.", profileChangeData2.ObjectGuid, profileChangeData2.DistinguishedName);
							}
							dictionary.Add("failures", itemIdFailures.Count.ToString(CultureInfo.InvariantCulture));
							dictionary.Add("batchretrycount", num.ToString(CultureInfo.InvariantCulture));
							sPReliabilityMonitor.UnexpectedFailure(TaggingUtilities.ReserveTag(8762885u), "UserProfileADImportJob_Freshness exceptions thrown and retries have been exhausted.", dictionary);
							throw new ADImportBatchAbortException(text, ex);
						}
						Thread.Sleep(DelaySecondsBetweenRetries * 1000);
						continue;
					}
					finally
					{
						externalTimeSpent.Stop();
					}
					break;
				}
			}
			return ImportExportId;
		}
	}

	internal void EndBatchSeries(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration serverConfig, LdapConnection ldapConnection, bool finalizeProfileImport, Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping adMapping, long? importExportId, out List<Guid> itemIdSuccesses, out Dictionary<Guid, string> itemIdFailures, Stopwatch externalTimeSpent, out int countAdds, out int countDeletes, out int countUpdates)
	{
		itemIdSuccesses = null;
		itemIdFailures = null;
		countAdds = 0;
		countDeletes = 0;
		countUpdates = 0;
		lock (m_syncBatch)
		{
			if (ImportExportId == -1 && importExportId.HasValue)
			{
				ULS.SendTraceTag(1083401u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "EndBatchSeries: Setting incoming importExportId '{0}' for Tenant '{1}' in recovery mode.", ImportExportId, TenantDN);
				SetImportExportId(importExportId.Value);
			}
			SendCurrentBatch(serverConfig, ldapConnection, adMapping, out itemIdSuccesses, out itemIdFailures, externalTimeSpent, out countAdds, out countDeletes, out countUpdates);
			if (finalizeProfileImport)
			{
				FlushProfileImportExportId(serverConfig, ProfileServiceEndPoint, externalTimeSpent);
			}
		}
	}
}
