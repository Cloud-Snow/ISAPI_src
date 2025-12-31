using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.DirectoryServices;
using System.DirectoryServices.Protocols;
using System.Globalization;
using System.IO;
using System.Runtime.Serialization.Formatters.Binary;
using System.Text;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.UserProfiles.ADImport;

internal class ProfileConfiguration : Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration
{
	[Serializable]
	private class CookieInfo
	{
		internal byte[] lastFullCookie;

		internal byte[] incompleteCookie;

		internal string preferredDc;

		internal DateTime whenSaved;
	}

	internal const string ProfileImportExportHttpProtocolPrefix = "http://";

	internal const string ProfileImportExportDirectProtocolPrefix = "direct://";

	internal const string ProfileImportExportDirectSecureProtocolPrefix = "directs://";

	internal const string ProfileImportExportServicePath = "/_vti_bin/profileimportexportservice.asmx";

	internal const long InvalidImportExportId = -1L;

	internal const int DefaultMaxPayloadsPerBatch = 2000;

	internal const int DefaultMaxBufferSize = 4194304;

	internal const int DefaultMaxReceiveBufferSize = 4194304;

	internal const int DefaultTimeoutSeconds = 300;

	internal const int DefaultDelaySecondsBetweenRetries = 30;

	internal const int DefaultMaxProfileRetryCount = 3;

	internal const int DefaultMaxBatchesPerDispatcher = 50;

	internal const int DirSyncLinkAttributeMaxValueCount = 5000;

	internal const long DefaultDelayBetweenLastModifiedCollectionSeconds = 60L;

	private string upaScheme;

	internal Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping mapping;

	internal Microsoft.Office.Server.Administration.UserProfileApplication upa;

	internal ProfileTypePropertyManager propManager;

	internal static Guid DefaultPartitionId = SPServiceApplicationUtilities.DefaultPartitionId;

	internal int batchSize = 2000;

	internal int bufferSize = 4194304;

	internal int receiveBufferSize = 4194304;

	internal int timeoutSeconds = 300;

	internal int delaySecondsBetweenRetries = 30;

	internal int retryCount = 3;

	internal int maxBatches = 50;

	private bool bailedOut;

	private bool sawOldData;

	private bool isFullSync;

	private Microsoft.Office.Server.UserProfiles.ADImport.ImportPhase aDImportPhase;

	private string importDomain;

	internal string upaHost = "dummyHost";

	internal int upaPort = 10000;

	internal Guid upaAppId = Guid.Empty;

	internal bool isMultiTenant = true;

	private bool isCrossForest;

	internal Guid dcid;

	private CookieInfo cookieInfo;

	private BinaryFormatter formatter = new BinaryFormatter();

	private static readonly byte[] incompleteMark = new byte[10] { 83, 80, 65, 68, 67, 111, 111, 107, 105, 101 };

	internal long MaximumFailuresPerDirSyncScan = 5000000L;

	internal int MaximumTermsPerLdapFilter = 100;

	internal DateTime LastModifiedTimeCollection { get; set; }

	internal long DelayBetweenLastModifiedCollectionSeconds { get; private set; }

	internal int MaxPayloadsPerBatch
	{
		get
		{
			return batchSize;
		}
		set
		{
			batchSize = value;
		}
	}

	internal int MaxBufferSize
	{
		get
		{
			return bufferSize;
		}
		set
		{
			bufferSize = value;
		}
	}

	internal int MaxReceiveBufferSize
	{
		get
		{
			return receiveBufferSize;
		}
		set
		{
			receiveBufferSize = value;
		}
	}

	internal int TimeoutSeconds
	{
		get
		{
			return timeoutSeconds;
		}
		set
		{
			timeoutSeconds = value;
		}
	}

	internal int DelaySecondsBetweenRetries
	{
		get
		{
			return delaySecondsBetweenRetries;
		}
		set
		{
			delaySecondsBetweenRetries = value;
		}
	}

	internal int MaxProfileRetryCount
	{
		get
		{
			return retryCount;
		}
		set
		{
			retryCount = value;
		}
	}

	internal int MaxBatchesPerDispatcher
	{
		get
		{
			return maxBatches;
		}
		set
		{
			maxBatches = value;
		}
	}

	internal bool BailedOut
	{
		get
		{
			return bailedOut;
		}
		set
		{
			ULS.SendTraceTag(1627618u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "Setting profileConfig Bailout to value =  {0}", value);
			bailedOut = value;
		}
	}

	internal bool SawOldData
	{
		get
		{
			return sawOldData;
		}
		set
		{
			sawOldData = value;
		}
	}

	internal bool IsFullSync
	{
		get
		{
			return isFullSync;
		}
		set
		{
			isFullSync = value;
		}
	}

	internal Microsoft.Office.Server.UserProfiles.ADImport.ImportPhase ADImportPhase
	{
		get
		{
			return aDImportPhase;
		}
		set
		{
			if (aDImportPhase != value)
			{
				Microsoft.Office.Server.UserProfiles.ADImport.ADImportPerfCounter.ResetCounters();
				Microsoft.Office.Server.UserProfiles.ADImport.ADImportPerfCounter.SetPhase(value);
			}
			aDImportPhase = value;
		}
	}

	internal string ImportDomain => importDomain;

	internal bool IsCrossForest => isCrossForest;

	internal Guid DCId
	{
		get
		{
			return dcid;
		}
		set
		{
			dcid = value;
		}
	}

	internal bool ShouldStop
	{
		get
		{
			Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportJob job = upa.GetJob<Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportJob>();
			if (job != null && job.ShouldStop)
			{
				return true;
			}
			return false;
		}
	}

	internal string PreferredDc => cookieInfo.preferredDc;

	internal ProfileConfiguration()
	{
	}

	internal ProfileConfiguration(Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping mapping, string rootDn, Microsoft.Office.Server.Administration.UserProfileApplication upa)
		: base(mapping.DcName, rootDn)
	{
		this.mapping = mapping;
		this.upa = upa;
		DeserializeCookie();
		Uri uri = upa.Uri;
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(upa);
		UserProfileConfigManager userProfileConfigManager = new UserProfileConfigManager(proxy, DefaultPartitionId);
		propManager = userProfileConfigManager.ProfilePropertyManager.GetProfileTypeProperties(ProfileType.User);
		SPAdministrationWebApplication instanceLocalToFarm = SPAdministrationWebApplication.GetInstanceLocalToFarm(SPFarm.Local);
		if (instanceLocalToFarm != null)
		{
			uri = instanceLocalToFarm.GetResponseUri(SPUrlZone.Default);
		}
		upaScheme = uri.Scheme;
		upaHost = uri.Host;
		upaPort = uri.Port;
		upaAppId = upa.Id;
		isMultiTenant = SPServiceApplicationUtilities.GetPartitionOptions(upa) != SPPartitionOptions.UnPartitioned;
		isCrossForest = upa.IsCrossForestADImport;
		DelayBetweenLastModifiedCollectionSeconds = GetDelayBetweenLastModifiedCollectionSeconds(this);
		LastModifiedTimeCollection = DateTime.MinValue;
	}

	internal static long GetDelayBetweenLastModifiedCollectionSeconds(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration profileConfig)
	{
		if (!(profileConfig is Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration profileConfiguration))
		{
			return 60L;
		}
		return profileConfiguration.upa.ConfigPropertyItems.DelayBetweenLastModifiedCollectionSeconds;
	}

	internal static int GetMaxPayloadsPerBatch(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration profileConfig)
	{
		return ((Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration)profileConfig).MaxPayloadsPerBatch;
	}

	internal static int GetMaxBufferSize(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration profileConfig)
	{
		return ((Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration)profileConfig).MaxBufferSize;
	}

	internal static int GetMaxReceiveBufferSize(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration profileConfig)
	{
		return ((Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration)profileConfig).MaxReceiveBufferSize;
	}

	internal static int GetTimeoutSeconds(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration profileConfig)
	{
		return ((Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration)profileConfig).TimeoutSeconds;
	}

	internal static int GetDelaySecondsBetweenRetries(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration profileConfig)
	{
		return ((Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration)profileConfig).DelaySecondsBetweenRetries;
	}

	internal static int GetMaxProfileRetryCount(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration profileConfig)
	{
		return ((Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration)profileConfig).MaxProfileRetryCount;
	}

	internal static int GetMaxBatchesPerDispatcher(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration profileConfig)
	{
		return ((Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration)profileConfig).MaxBatchesPerDispatcher;
	}

	internal void SetImportDomain(LdapConnection ldapConnection, string userName, string password)
	{
		importDomain = GetDomain(ldapConnection, base.RootDn, dcName, userName, password, doNotChaseReferrals: false);
	}

	internal string GetDomain(LdapConnection ldapConnection, string rootDN, string dcName, string userName, string password, bool doNotChaseReferrals)
	{
		string text = null;
		if (ldapConnection == null)
		{
			throw new ArgumentNullException("ldapConnection");
		}
		if (string.IsNullOrEmpty(dcName))
		{
			throw new ArgumentNullException("dcName");
		}
		if (!string.IsNullOrEmpty(userName) && string.IsNullOrEmpty(password))
		{
			throw new ArgumentNullException("password");
		}
		string text2 = null;
		string text3 = null;
		string text4 = null;
		string text5 = "LDAP://" + dcName + "/rootDSE";
		ReferralChasingOptions referralChasing = ldapConnection.SessionOptions.ReferralChasing;
		DirectoryEntry directoryEntry = null;
		try
		{
			if (doNotChaseReferrals)
			{
				ldapConnection.SessionOptions.ReferralChasing = ReferralChasingOptions.None;
			}
			directoryEntry = ((!string.IsNullOrEmpty(userName)) ? new DirectoryEntry(text5, userName, password) : new DirectoryEntry(text5));
			if (directoryEntry == null || directoryEntry.Properties == null || directoryEntry.Properties["configurationNamingContext"] == null || directoryEntry.Properties["configurationNamingContext"].Value == null)
			{
				string output = "GetDomain: Cannot obtain RootDSE or ConfigurationNamingContext for rootDN '" + rootDN + "' at LDAP Url '" + text5 + "'. Will compute domain from FQDN.";
				ULS.SendTraceTag(1111324u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, output);
			}
			else
			{
				text2 = (string)directoryEntry.Properties["configurationNamingContext"].Value;
				string text6 = "LDAP://" + text2;
				string ldapFilter = "(&(objectClass=crossRefContainer))";
				string[] value = new string[1] { "distinguishedName" };
				SearchRequest searchRequest = new SearchRequest(text2, ldapFilter, System.DirectoryServices.Protocols.SearchScope.OneLevel, (string[])null);
				searchRequest.Attributes.AddRange(value);
				searchRequest.TimeLimit = new TimeSpan(TimeoutSeconds);
				SearchResponse searchResponse = (SearchResponse)ldapConnection.SendRequest(searchRequest);
				if (searchResponse == null || searchResponse.ResultCode != ResultCode.Success || searchResponse.Entries == null || searchResponse.Entries.Count <= 0 || !searchResponse.Entries[0].Attributes.Contains("distinguishedName"))
				{
					string output2 = "GetDomain: Cannot obtain ConfigurationNamingContext or Partitions DN for rootDN '" + rootDN + "'. Will compute domain from FQDN.";
					ULS.SendTraceTag(2130639u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, output2);
				}
				else
				{
					DirectoryAttribute directoryAttribute = searchResponse.Entries[0].Attributes["distinguishedName"];
					if (directoryAttribute == null)
					{
						throw new ADImportInvalidDataException("GetDomain: Search Response for CNC contains DN attribute but we cannot get the attribute object!");
					}
					object[] values = directoryAttribute.GetValues(typeof(string));
					if (values == null || values.Length <= 0)
					{
						throw new ADImportInvalidDataException("GetDomain: Search Response for CNC contains DN attribute bug we cannot get its value!");
					}
					text3 = (string)values[0];
					string ldapFilter2 = "(objectClass=crossRef)";
					string[] value2 = new string[2] { "nETBIOSName", "ncName" };
					SearchRequest searchRequest2 = new SearchRequest(text3, ldapFilter2, System.DirectoryServices.Protocols.SearchScope.OneLevel, (string[])null);
					searchRequest2.Attributes.AddRange(value2);
					SearchResponse searchResponse2 = (SearchResponse)ldapConnection.SendRequest(searchRequest2);
					if (searchResponse2 == null || searchResponse2.ResultCode != ResultCode.Success || searchResponse2.Entries == null || searchResponse2.Entries.Count <= 0)
					{
						string output3 = "GetDomain: Response for crossRef object search is invalid for rootDN '" + rootDN + "' at ConfigurationNamingContext '" + text6 + "' at PartitionsContainer '" + text3 + "'. Will compute domain from FQDN.";
						ULS.SendTraceTag(1111326u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, output3);
					}
					else
					{
						string output4 = "GetDomain: Response for crossRef object search at PartitionsContainer '" + text3 + "' returned " + searchResponse2.Entries.Count + " entries...";
						ULS.SendTraceTag(1111327u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, output4);
						int num = 0;
						foreach (SearchResultEntry entry in searchResponse2.Entries)
						{
							num = checked(num + 1);
							if (!entry.Attributes.Contains("ncName") || !entry.Attributes.Contains("nETBIOSName"))
							{
								continue;
							}
							DirectoryAttribute directoryAttribute2 = entry.Attributes["ncName"];
							if (directoryAttribute2 == null)
							{
								continue;
							}
							object[] values2 = directoryAttribute2.GetValues(typeof(string));
							if (values2 != null && values2.Length > 0)
							{
								text4 = (string)values2[0];
							}
							if (string.Compare(text4, rootDN, StringComparison.OrdinalIgnoreCase) != 0)
							{
								continue;
							}
							directoryAttribute2 = entry.Attributes["nETBIOSName"];
							if (directoryAttribute2 != null)
							{
								values2 = directoryAttribute2.GetValues(typeof(string));
								if (values2 != null && values2.Length > 0)
								{
									text = (string)values2[0];
								}
								ULS.SendTraceTag(1111328u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "GetDomain: Found NetBIOS Domain Name for entry# {0}: at rootDN '{1}', ConfigurationNamingContext '{2}', PartitionsContainer '{3}', ncName '{4}', nETBIOSName '{5}'.", num, rootDN, text6, text3, text4, text);
								break;
							}
						}
					}
				}
			}
		}
		catch (DirectoryServicesCOMException ex)
		{
			ULS.SendTraceTag(1111329u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "GetDomain: Exception while getting NetBIOS Domain Name, reverting to default behavior of using the FQDN. Exception: {0}", ex.ToString());
		}
		catch (LdapException ex2)
		{
			if (ex2.ErrorCode == 81)
			{
				throw;
			}
			if (!doNotChaseReferrals && referralChasing != ReferralChasingOptions.None)
			{
				return GetDomain(ldapConnection, rootDn, dcName, userName, password, doNotChaseReferrals: true);
			}
			ULS.SendTraceTag(2405858u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "GetDomain: Exception while getting NetBIOS Domain Name, reverting to default behavior of using the FQDN. Exception: {0}", ex2.ToString());
		}
		finally
		{
			ldapConnection.SessionOptions.ReferralChasing = referralChasing;
			directoryEntry?.Dispose();
		}
		if (string.IsNullOrEmpty(text))
		{
			string[] array = rootDN.Split(',');
			string[] array2 = array;
			foreach (string text7 in array2)
			{
				if (text7.StartsWith("DC=", StringComparison.OrdinalIgnoreCase))
				{
					text = text7.Substring(3);
					text = text.ToUpperInvariant();
					break;
				}
			}
			ULS.SendTraceTag(1111330u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "GetDomain: Obtained domain '{0}' using the FQDN.", text);
		}
		return text;
	}

	internal static string GetProfileServiceProtocolPrefix(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration serverConfig)
	{
		return ((Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration)serverConfig).GetProfileServiceProtocolPrefix();
	}

	internal string GetProfileServiceProtocolPrefix()
	{
		if (upaScheme != null && upaScheme == "https")
		{
			return "directs://";
		}
		return "direct://";
	}

	internal static List<string> GetProfileServiceHostNames(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration serverConfig, LdapConnection ldapConnection, string tenantDN)
	{
		return ((Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration)serverConfig).GetProfileServiceHostNames(ldapConnection, tenantDN);
	}

	internal List<string> GetProfileServiceHostNames(LdapConnection ldapConnection, string tenantDN)
	{
		List<string> list = new List<string>();
		list.Add(upaHost);
		return list;
	}

	internal static int GetProfileServicePort(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration serverConfig, LdapConnection ldapConnection, string tenantDN)
	{
		return ((Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration)serverConfig).GetProfileServicePort(ldapConnection, tenantDN);
	}

	internal int GetProfileServicePort(LdapConnection ldapConnection, string tenantDN)
	{
		return upaPort;
	}

	internal static Guid GetProfileServiceApplicationId(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration serverConfig, LdapConnection ldapConnection, string tenantDN)
	{
		return ((Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration)serverConfig).GetProfileServiceApplicationId(ldapConnection, tenantDN);
	}

	internal Guid GetProfileServiceApplicationId(LdapConnection ldapConnection, string tenantDN)
	{
		return upaAppId;
	}

	internal static bool IsMappedTenant(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration serverConfrig, LdapConnection ldapConnection, string rootDn, string tenantDN)
	{
		return ((Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration)serverConfrig).IsMappedTenant(ldapConnection, rootDn, tenantDN);
	}

	internal bool IsMappedTenant(LdapConnection ldapConnection, string rootDn, string tenantDN)
	{
		bool result = false;
		if (IsProfileMultiTenant())
		{
			string strB = upa.NormalizeConnectionSynchronizationOU(tenantDN, throwIfNoOU: false);
			foreach (Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU importOU in mapping.ImportOUs)
			{
				if (string.Compare(importOU.OU, strB, StringComparison.OrdinalIgnoreCase) == 0)
				{
					result = true;
					break;
				}
			}
		}
		else
		{
			foreach (Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU importOU2 in mapping.ImportOUs)
			{
				if (tenantDN.IndexOf(importOU2.OU, StringComparison.OrdinalIgnoreCase) >= 0)
				{
					result = true;
					break;
				}
			}
		}
		return result;
	}

	internal static bool MustFilterOutUnlicensed(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration serverConfig, LdapConnection ldapConnection, string rootDn, string tenantDN)
	{
		return ((Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration)serverConfig).MustFilterOutUnlicensed(ldapConnection, rootDn, tenantDN);
	}

	internal bool MustFilterOutUnlicensed(LdapConnection ldapConnection, string rootDn, string tenantDN)
	{
		if (IsProfileMultiTenant())
		{
			string strB = upa.NormalizeConnectionSynchronizationOU(tenantDN, throwIfNoOU: false);
			foreach (Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU importOU in mapping.ImportOUs)
			{
				if (string.Compare(importOU.OU, strB, StringComparison.OrdinalIgnoreCase) == 0)
				{
					return importOU.FilterOutUnlicensed;
				}
			}
		}
		return false;
	}

	internal static bool IsProfileMultiTenant(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration serverConfig)
	{
		return ((Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration)serverConfig).IsProfileMultiTenant();
	}

	internal bool IsProfileMultiTenant()
	{
		return isMultiTenant;
	}

	internal static Guid GetDCId(Microsoft.Office.Server.UserProfiles.ADImport.ServerConfiguration serverConfig)
	{
		return ((Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration)serverConfig).DCId;
	}

	internal static bool QueueSearchResultEntry(Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration profileConfig, LdapConnection ldapConnection, string rootDn, SearchResultEntry entry, out List<Guid> itemIdSuccesses, out Dictionary<Guid, string> itemIdFailures, out List<Guid> itemIdOUFiltered, Stopwatch externalTimeSpent, int loopCount, out int countAdds, out int countDeletes, out int countUpdates)
	{
		itemIdSuccesses = null;
		itemIdFailures = null;
		itemIdOUFiltered = new List<Guid>();
		countAdds = 0;
		countDeletes = 0;
		countUpdates = 0;
		Microsoft.Office.Server.UserProfiles.ADImport.Provisioner provisioner = Microsoft.Office.Server.UserProfiles.ADImport.Provisioner.CreateProvisioner(profileConfig, ldapConnection, entry, profileConfig.IsProfileMultiTenant());
		if (provisioner == null || provisioner.Item == null || string.IsNullOrEmpty(provisioner.Item.TenantDN))
		{
			Microsoft.Office.Server.UserProfiles.ADImport.ADImportPerfCounter.IncrementIgnoresBy(1L);
			return false;
		}
		bool flag = profileConfig.MustFilterOutUnlicensed(ldapConnection, rootDn, provisioner.Item.TenantDN);
		if (!provisioner.Item.IsDeleted && !provisioner.Item.HasLicense && (provisioner.Item.ItemType == 1 || provisioner.Item.ItemType == 4) && flag)
		{
			Microsoft.Office.Server.UserProfiles.ADImport.ADImportPerfCounter.IncrementIgnoresBy(1L);
			return false;
		}
		provisioner.Item.FilterOutUserCreation = flag;
		if (!provisioner.Item.IsDeleted && !profileConfig.IsMappedTenant(ldapConnection, rootDn, provisioner.Item.TenantDN))
		{
			Microsoft.Office.Server.UserProfiles.ADImport.ADImportPerfCounter.IncrementIgnoresBy(1L);
			itemIdOUFiltered.Add(provisioner.Item.ObjectGuid);
			return false;
		}
		Microsoft.Office.Server.UserProfiles.ADImport.ProfileDispatcher.QueueItemChange(provisioner, profileConfig.mapping, provisioner.Item.IsDeleted, out itemIdSuccesses, out itemIdFailures, externalTimeSpent, loopCount, profileConfig.propManager, out countAdds, out countDeletes, out countUpdates);
		ULS.SendTraceTag(1083339u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "QueueSearchResultEntry: Finished Queuing DistinguishedName '{0}'.", provisioner.Item.ItemDN);
		Microsoft.Office.Server.UserProfiles.ADImport.ADImportPerfCounter.IncrementAddsInBatchBy(countAdds);
		Microsoft.Office.Server.UserProfiles.ADImport.ADImportPerfCounter.IncrementDeletesInBatchBy(countDeletes);
		Microsoft.Office.Server.UserProfiles.ADImport.ADImportPerfCounter.IncrementUpdatesInBatchBy(countUpdates);
		if (itemIdSuccesses != null)
		{
			Microsoft.Office.Server.UserProfiles.ADImport.ADImportPerfCounter.IncrementSuccessesBy(itemIdSuccesses.Count);
		}
		if (itemIdFailures != null)
		{
			Microsoft.Office.Server.UserProfiles.ADImport.ADImportPerfCounter.IncrementFailuresBy(itemIdFailures.Count);
		}
		return true;
	}

	internal static void Flush(Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration profileConfig, LdapConnection ldapConnection, Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping adMapping, bool bFinalCall, bool finalizeProfileImport, out List<Guid> itemIdSuccesses, out Dictionary<Guid, string> itemIdFailures, Stopwatch externalTimeSpent, out int countAdds, out int countDeletes, out int countUpdates)
	{
		Microsoft.Office.Server.UserProfiles.ADImport.ProfileDispatcher.Flush(profileConfig, ldapConnection, adMapping, bFinalCall, finalizeProfileImport, out itemIdSuccesses, out itemIdFailures, externalTimeSpent, out countAdds, out countDeletes, out countUpdates);
	}

	internal string CookieToLogString(byte[] cookie)
	{
		StringBuilder stringBuilder = new StringBuilder();
		int num = 500;
		if (SawOldData)
		{
			num = 1073741823;
		}
		checked
		{
			if (cookie != null)
			{
				int num2 = 0;
				if (cookie.Length <= num * 2)
				{
					for (num2 = 0; num2 < cookie.Length; num2++)
					{
						stringBuilder.Append(cookie[num2].ToString("X2", CultureInfo.InvariantCulture));
					}
				}
				else
				{
					for (num2 = 0; num2 < num; num2++)
					{
						stringBuilder.Append(cookie[num2].ToString("X2", CultureInfo.InvariantCulture));
					}
					stringBuilder.Append("..");
					for (num2 = cookie.Length - num; num2 < cookie.Length; num2++)
					{
						stringBuilder.Append(cookie[num2].ToString("X2", CultureInfo.InvariantCulture));
					}
				}
			}
			else
			{
				stringBuilder.Append("<NULL>");
			}
			return stringBuilder.ToString();
		}
	}

	internal string LdapServersToLogString(LdapConnection ldapConnection)
	{
		StringBuilder stringBuilder = new StringBuilder("LDAP Servers: ");
		checked
		{
			if (ldapConnection != null && ldapConnection.Directory != null && (LdapDirectoryIdentifier)ldapConnection.Directory != null)
			{
				LdapDirectoryIdentifier ldapDirectoryIdentifier = (LdapDirectoryIdentifier)ldapConnection.Directory;
				int num;
				for (num = 0; num < ldapDirectoryIdentifier.Servers.Length; num++)
				{
					if (num > 0)
					{
						stringBuilder.Append(", ");
					}
					stringBuilder.Append("#");
					stringBuilder.Append((num + 1).ToString(CultureInfo.InvariantCulture));
					stringBuilder.Append(": '");
					stringBuilder.Append(ldapDirectoryIdentifier.Servers[num]);
					stringBuilder.Append("'");
					num++;
				}
				stringBuilder.Append(". LDAP FQDN: '");
				stringBuilder.Append(ldapDirectoryIdentifier.FullyQualifiedDnsHostName);
				stringBuilder.Append("'");
			}
			stringBuilder.Append(". LDAP Session HostName: '");
			stringBuilder.Append((ldapConnection.SessionOptions != null && !string.IsNullOrEmpty(ldapConnection.SessionOptions.HostName)) ? ldapConnection.SessionOptions.HostName : string.Empty);
			stringBuilder.Append("'");
			return stringBuilder.ToString();
		}
	}

	internal byte[] RetrieveCookie(LdapConnection ldapConnection, string rootDn)
	{
		return cookieInfo.incompleteCookie;
	}

	internal void SaveCookie(LdapConnection ldapConnection, string rootDn, byte[] cookie, bool bMoreData)
	{
		bool flag = true;
		if (cookieInfo.incompleteCookie == null)
		{
			if (cookie != null)
			{
				flag = false;
			}
		}
		else if (cookie == null)
		{
			flag = false;
		}
		else if (cookieInfo.incompleteCookie.Length != cookie.Length)
		{
			flag = false;
		}
		else
		{
			for (int i = 0; i < cookie.Length; i = checked(i + 1))
			{
				if (cookieInfo.incompleteCookie[i] != cookie[i])
				{
					flag = false;
					break;
				}
			}
		}
		if (SawOldData)
		{
			ULS.SendTraceTag(2405859u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "SaveCookie: Saw old data form Active Directory! Previous cookie is: '{0}'", CookieToLogString(cookieInfo.incompleteCookie));
		}
		SerializeCookie(cookie, bMoreData);
		ULS.SendTraceTag(1708379u, ULSCat.msoulscat_SPS_UserProfiles, (flag || cookie == null || SawOldData) ? ULSTraceLevel.High : ULSTraceLevel.Medium, "SaveCookie: Saved {0} dirSync cookie with bMoreData '{1}' for rootDn '{2}' on '{3}': Cookie = '{4}'", flag ? "OLD" : "NEW", bMoreData, rootDn, LdapServersToLogString(ldapConnection), CookieToLogString(cookie));
	}

	internal void SaveFailures(string rootDn, bool fOUFiltered, List<Guid> itemIdFailures)
	{
		Dictionary<Guid, string> dictionary = new Dictionary<Guid, string>();
		foreach (Guid itemIdFailure in itemIdFailures)
		{
			if (!dictionary.ContainsKey(itemIdFailure))
			{
				dictionary.Add(itemIdFailure, null);
			}
		}
		SaveFailures(rootDn, fOUFiltered, dictionary);
	}

	internal void SaveFailures(string rootDn, bool fOUFiltered, Dictionary<Guid, string> itemIdFailures)
	{
		if (!fOUFiltered)
		{
			Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportFailedItems.Add(upa, mapping.DcId, fOUFiltered, itemIdFailures, IsProfileMultiTenant());
		}
	}

	internal void RetrieveFailures(string rootDn, out List<Guid> itemIdFailures)
	{
		if (upa.ActiveDirectoryImportFailedRetryCount >= upa.ActiveDirectoryImportFailedRetryThreshold)
		{
			itemIdFailures = Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportFailedItems.GetItems(upa, mapping.DcId);
		}
		else
		{
			itemIdFailures = Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportFailedItems.GetCurrentRunItems(upa, mapping.DcId);
		}
	}

	internal void RemoveAllFailures()
	{
		Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportFailedItems.RemoveAll(upa, mapping.DcId);
	}

	internal bool SetNewPreferredDc()
	{
		bool flag = cookieInfo.incompleteCookie != cookieInfo.lastFullCookie;
		if (flag && cookieInfo.whenSaved.AddMinutes(upa.ActiveDirectoryImportDcTimeoutInMinutes) > DateTime.UtcNow)
		{
			ULS.SendTraceTag(3541075u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "SetNewPreferredDc: Found a non-expired incomplete cookie saved on {0}. Rejecting the call.", cookieInfo.whenSaved);
			return false;
		}
		string domainController = GetDomainController(mapping.DcName);
		if (string.Compare(cookieInfo.preferredDc, domainController, StringComparison.OrdinalIgnoreCase) == 0)
		{
			ULS.SendTraceTag(3541076u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "SetNewPreferredDc: GetDCName returned the same domain controller. Nothing changed.");
			return false;
		}
		if (flag)
		{
			ULS.SendTraceTag(3541077u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "SetNewPreferredDc: Found an expired incomplete cookie saved on {0}. Switch to the last known complete cookie.", cookieInfo.whenSaved);
			cookieInfo.incompleteCookie = cookieInfo.lastFullCookie;
		}
		ULS.SendTraceTag(3541078u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "SetNewPreferredDc: Switching the domain controller from {0} to {1}", cookieInfo.preferredDc, domainController);
		cookieInfo.preferredDc = domainController;
		return true;
	}

	private void DeserializeCookie()
	{
		byte[] syncCookie = mapping.SyncCookie;
		bool flag = false;
		if (syncCookie != null && syncCookie.Length > incompleteMark.Length)
		{
			flag = true;
			for (int i = 0; i < incompleteMark.Length; i = checked(i + 1))
			{
				if (incompleteMark[i] != syncCookie[i])
				{
					flag = false;
					break;
				}
			}
		}
		if (!flag)
		{
			cookieInfo = new CookieInfo();
			cookieInfo.lastFullCookie = syncCookie;
			cookieInfo.incompleteCookie = syncCookie;
			cookieInfo.preferredDc = GetDomainController(mapping.DcName);
			ULS.SendTraceTag(3515008u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "DeserializeCookie: Found a {0} cookie. Sync from DC: '{1}'.", (syncCookie == null) ? "null" : "complete", cookieInfo.preferredDc);
			return;
		}
		using MemoryStream memoryStream = new MemoryStream(syncCookie);
		memoryStream.Position = incompleteMark.Length;
		cookieInfo = (CookieInfo)formatter.Deserialize(memoryStream);
		ULS.SendTraceTag(3515010u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "DeserializeCookie: Found an incomplete cookie saved on {0}. Sync from DC: '{1}'.", cookieInfo.whenSaved, cookieInfo.preferredDc);
	}

	private static string GetDomainController(string domainName)
	{
		try
		{
			return Microsoft.Office.Server.UserProfiles.DS.GetDCName(domainName);
		}
		catch (Microsoft.Office.Server.UserProfiles.DSDomainNotFoundException)
		{
			return domainName;
		}
	}

	private void SerializeCookie(byte[] cookie, bool bMoreData)
	{
		CookieInfo cookieInfo = new CookieInfo();
		cookieInfo.preferredDc = this.cookieInfo.preferredDc;
		cookieInfo.incompleteCookie = cookie;
		cookieInfo.whenSaved = DateTime.UtcNow;
		if (bMoreData)
		{
			cookieInfo.lastFullCookie = this.cookieInfo.lastFullCookie;
			using MemoryStream memoryStream = new MemoryStream();
			memoryStream.Write(incompleteMark, 0, incompleteMark.Length);
			formatter.Serialize(memoryStream, this.cookieInfo);
			memoryStream.Flush();
			memoryStream.SetLength(memoryStream.Position);
			cookie = memoryStream.ToArray();
		}
		else
		{
			cookieInfo.lastFullCookie = cookie;
		}
		mapping.SyncCookie = cookie;
		this.cookieInfo = cookieInfo;
	}
}
