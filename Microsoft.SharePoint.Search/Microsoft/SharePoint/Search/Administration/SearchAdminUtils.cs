using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Data;
using System.Data.SqlClient;
using System.Data.SqlTypes;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Management;
using System.Net.Security;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security;
using System.Security.Cryptography.X509Certificates;
using System.Security.Permissions;
using System.Security.Principal;
using System.ServiceModel;
using System.Text;
using System.Text.RegularExpressions;
using System.Threading;
using Microsoft.IdentityModel.Claims;
using Microsoft.Search.Administration.Security;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;
using Microsoft.Win32;

namespace Microsoft.SharePoint.Search.Administration;

internal static class SearchAdminUtils
{
	internal enum GathererPauseReason
	{
		GPR_INTERNAL = 1
	}

	internal enum SearchApplicationPauseReason
	{
		SAPR_CRAWL_TOPOLOGY_CHANGE = 1,
		SAPR_BACKUP_RESTORE = 2,
		SAPR_VSS_BACKUP = 4,
		SAPR_QUERY_SERVER_UNAVAILABLE = 8,
		SAPR_PAUSE_FOR_REFACTORING = 32,
		SAPS_PAUSE_FOR_LINK_REFACTORING = 64,
		SAPR_PAUSE_FOR_EXTERNAL_REQUEST = 128,
		SAPR_PAUSE_FOR_INDEX_RESET = 256,
		SAPR_PAUSE_FOR_INDEX_REPARTITIONING = 512,
		SAPR_SEARCH_SETTINGS_TOPOLOGY_CHANGE = 1024,
		SAPR_PAUSE_ALL_REASONS = int.MaxValue
	}

	internal enum SearchApplicationPauseLevel
	{
		SAPL_PAUSE_MASTER_MERGE = 1,
		SAPL_PAUSE_CRAWLS
	}

	internal enum ContentIndexFlags
	{
		CIF_STATE_SHADOW_MERGE = 1,
		CIF_STATE_MASTER_MERGE = 2,
		CIF_STATE_CONTENT_SCAN_REQUIRED = 4,
		CIF_STATE_ANNEALING_MERGE = 8,
		CIF_STATE_INDEX_MIGRATION_MERGE = 0x10,
		CIF_STATE_LOW_MEMORY = 0x20,
		CIF_STATE_HIGH_IO = 0x40,
		CIF_STATE_MASTER_MERGE_PAUSED = 0x80,
		CIF_STATE_BATTERY_POWER = 0x100,
		CIF_STATE_USER_ACTIVE = 0x200,
		CIF_STATE_DELETION_MERGE = 0x400,
		CIF_STATE_LOW_DISK = 0x800,
		CIF_STATE_PAUSED_FOR_BACKUP = 0x1000,
		CIF_STATE_PARTITION_SPLIT_RUNNING = 0x2000,
		CIF_STATE_PARTITION_SPLIT_DONE = 0x4000,
		CIF_STATE_MASTER_MERGE_ALLOWED = 0x8000,
		CIF_STATE_CI_CORRUPT = 0x10000
	}

	internal static class PropertyNames
	{
		internal const string AlertsEnabled = "alertsEnabled";

		internal const string AlertNotificationQuota = "alertNotificationQuota";

		internal const string AlertNotificationFormat = "alertNotificationFormat";

		internal const string AlertNotificationFormatVersion = "alertNotificationFormatVersion";

		internal const string CloudIndex = "cloudIndex";

		internal const string ApplicationDescription = "applicationDescription";

		internal const string ApplicationGUID = "applicationGUID";

		internal const string AutomaticallyCreatedStartAddresses = "automaticallyCreatedStartAddresses";

		internal const string DiacriticSensitive = "diacriticSensitive";

		internal const string DefaultSearchProvider = "defaultSearchProvider";

		internal const string EnableWindowsAuthenticationMode = "enableWindowsAuthenticationMode";

		internal const string EnableHitHighlighting = "hitHighLightingEnabled";

		internal const string FarmIdsForAlerts = "farmIdsForAlerts";

		internal const string FailedToDecryptDefaultContentAccessPassword = "failedToDecryptDefaultContentAccessPassword";

		internal const string FailedToDecryptCrawlRulePassword = "failedToDecryptCrawlRulePassword";

		internal const string Indexer = "indexer";

		internal const string IndexLocation = "indexLocation";

		internal const string MinutesBeforeAbandoningQueryComponent = "minutesBeforeAbandoningQueryComponent";

		internal const string MinimumReadyQueryComponentsPerPartition = "minimumReadyQueryComponentsPerPartition";

		internal const string NextDatabaseCleanup = "nextDatabaseCleanup";

		internal const string NeedsReset = "needsReset";

		internal const string NeedsResume = "needsResume";

		internal const string NeedsRestore = "needsRestore";

		internal const string NeedsStoreInAdminDB = "needsStoreInAdminDB";

		internal const string PluggableSecurityTrimmerIds = "qp_PluggableSecurityTrimmerIds";

		internal const string PluggableSecurityTrimmerTypeNames = "qp_PluggableSecurityTrimmerTypeNames";

		internal const string PluggableSecurityTrimmerProperties = "qp_PluggableSecurityTrimmerProperties";

		internal const string PluggableSecurityTrimmerIsPrePhase = "qp_PluggableSecurityTrimmerIsPrePhase";

		internal const string QueryAccessList = "queryAccessList";

		internal const string QuerySuggestionsEnabled = "querySuggestionsEnabled";

		internal const string PersonalQuerySuggestionsEnabled = "personalQuerySuggestionsEnabled";

		internal const string SearchCenterUrl = "searchCenterUrl";

		internal const string SharedSearchBoxSettings = "sharedSearchBoxSettings";

		internal const string HeadQueryFrequencyThreshold = "headQueryFrequencyThreshold";

		internal const string SearchDatabaseId = "searchDatabaseId";

		internal const string SearchAdminDatabaseId = "searchAdminDatabaseId";

		internal const string SearchGathererDatabaseId = "searchGathererDatabaseId";

		internal const string SearchAnalyticsReportingDatabaseId = "searchAnalyticsReportingDatabaseId";

		internal const string SearchLinksDatabaseId = "searchLinksDatabaseId";

		internal const string TripleDESKey = "tripleDESKey";

		internal const string AesEncryptionKey = "aesEncryptionKey";

		internal const string TermsOfServiceUri = "termsOfServiceUri";

		internal const string VerboseQueryMonitoring = "verboseQueryMonitoring";

		internal const string NameNormalizationEnabled = "nameNormalizationEnabled";

		internal const string NameNormalizationPreferredNamePID = "nameNormalizationPreferredNamePID";

		internal const string OldQLogCleanupDays = "oldQLogCleanupDays";

		internal const string LatencyBasedQueryThrottling = "latencyBasedQueryThrottling";

		internal const string CpuBasedQueryThrottling = "cpuBasedQueryThrottling";

		internal const string LoadBasedQueryThrottling = "loadBasedQueryThrottling";

		internal const string LatencyBasedQueryThrottlingGoal = "latencyBasedQueryThrottlingGoal";

		internal const string LatencyBasedQueryThrottlingMultipliers = "latencyBasedQueryThrottlingMultipliers";

		internal const string CpuBasedQueryThrottlingThreshold = "cpuBasedQueryThrottlingThreshold";

		internal const string LoadBasedQueryThrottlingThreshold = "loadBasedQueryThrottlingThreshold";

		internal const string UseSimpleSchemaUI = "useSimpleSchemaUI";

		internal const string QscContentAlignmentEnabled = "QscContentAlignmentEnabled";

		internal const string QscMaxDictionarySize = "QscMaxDictionarySize";

		internal const string QscMaxProcessingTime = "QscMaxProcessingTime";

		internal const string QscDiacriticsInSuggestionsEnabled = "QscDiacriticsInSuggestionsEnabled";

		internal const string QscTermFrequencyThreshold = "QscTermFrequencyThreshold";

		internal const string QscSecurityTrimmingEnabled = "QscSecurityTrimmingEnabled";

		internal const string QscSpellingDictionary = "QscSpellingDictionary";

		internal const string DefaultQueryTimeout = "DefaultQueryTimeout";

		internal const string MaxQueryTimeout = "MaxQueryTimeout";

		internal const string MinimumPartialQueryTimeout = "MinimumPartialQueryTimeout";

		internal const string MaxKeywordQueryTextLength = "MaxKeywordQueryTextLength";

		internal const string DiscoveryMaxKeywordQueryTextLength = "DiscoveryMaxKeywordQueryTextLength";

		internal const string DiscoveryMaxRowLimit = "DiscoveryMaxRowLimit";

		internal const string MaxRankingModels = "MaxRankingModels";

		internal const string MaxRowLimit = "MaxRowLimit";

		internal const string AllowQueryDebugMode = "AllowQueryDebugMode";

		internal const string AllowPartialResults = "AllowPartialResults";

		internal const string DisablePreviewMetadataSubmission = "DisablePreviewMetadataSubmission";

		internal const string UseSearchSettingDbForLanguageResources = "UseSearchSettingDbForLanguageResources";

		internal const string LingComponentsThesaurusEnabled = "LingComponentsThesaurusEnabled";

		internal const string LingComponentsStemmingEnabled = "LingComponentsStemmingEnabled";

		internal const string LingComponentsQuerySpellingEnabled = "LingComponentsQuerySpellingEnabled";

		internal const string PeopleNamesImport_LastAttemptedTimeStamp = "ImportPeopleNames_LastAttemptedTime";

		internal const string PeopleNamesImport_LastCompletedTimeStamp = "ImportPeopleNames_LastCompletedTime";

		internal const string LingComponentsEntityExtractionEnabled = "LingComponentsEntityExtractionEnabled";

		internal const string RecsSecurityTrimmingEnabled = "RecsSecurityTrimmingEnabled";

		internal const string SearchContentServiceEndpoint = "SearchContentServiceEndpoint";

		internal const string SharedServiceMonitoringEnabled = "SharedServiceMonitoringEnabled";

		internal const string SharedServiceMonitoringInterval = "SharedServiceMonitoringInterval";

		internal const string SharedServiceMonitoringTenant = "SharedServiceMonitoringTenant";

		internal const string ContentProcessingEnrichmentServiceEndpoint = "cp_ContentProcessingEnrichmentServiceEndpoint";

		internal const string ContentProcessingEnrichmentServiceTrigger = "cp_ContentProcessingEnrichmentServiceTrigger";

		internal const string ContentProcessingEnrichmentServiceTimeout = "cp_ContentProcessingEnrichmentServiceTimeout";

		internal const string ContentProcessingEnrichmentServiceMaxFieldSize = "cp_ContentProcessingEnrichmentServiceMaxFieldSize";

		internal const string ContentProcessingEnrichmentServiceMaxRecordSize = "cp_ContentProcessingEnrichmentServiceMaxRecordSize";

		internal const string ContentProcessingEnrichmentServiceInputFields = "cp_ContentProcessingEnrichmentServiceInputFields";

		internal const string ContentProcessingEnrichmentServiceOutputFields = "cp_ContentProcessingEnrichmentServiceOutputFields";

		internal const string ContentProcessingEnrichmentServiceHiddenFields = "cp_ContentProcessingEnrichmentServiceHiddenFields";

		internal const string ContentProcessingEnrichmentServiceReadOnlyFields = "cp_ContentProcessingEnrichmentServiceReadOnlyFields";

		internal const string ContentProcessingEnrichmentServiceFailureMode = "cp_ContentProcessingEnrichmentServiceFailureMode";

		internal const string ContentProcessingEnrichmentServiceDebugMode = "cp_ContentProcessingEnrichmentServiceDebugMode";

		internal const string ContentProcessingEnrichmentServiceSendRawData = "cp_ContentProcessingEnrichmentServiceSendRawData";

		internal const string ContentProcessingEnrichmentServiceMaxRawDataSize = "cp_ContentProcessingEnrichmentServiceMaxRawDataSize";
	}

	internal delegate void SearchAdminUtilsUpdateDelegate();

	internal delegate void SearchAdminUtilsRefreshObjectDelegate();

	internal delegate void UpdateProgressDelegate(int progress);

	internal static class ContentTypeIds
	{
		internal const string Video = "0x0120D520A808";

		internal const string CloudVideo = "0x010100F3754F12A9B6490D9622A01FE9D8F012";

		internal const string MicroBlog = "0x01FD4FB0210AB50249908EAA47E6BD3CFE8B";

		internal const string MicroBlogReply = "0x01FD59A0DF25F1E14AB882D2C87D4874CF84";

		internal const string Wiki = "0x010108";

		internal const string EnterpriseWiki = "0x010100C568DB52D9D0A14D9B2FDCC96666E9F2007948130EC3DB064584E219954237AF39004C1F8B46085B4d22B1CDC3DE08CFFB9C";

		internal static string Discussion = SPBuiltInContentTypeId.Discussion.ToString();

		internal static string Reply = SPBuiltInContentTypeId.Message.ToString();
	}

	internal static class FileExtensions
	{
		internal static string[] Video = new string[9] { "wmv", "avi", "mpg", "asf", "mp4", "ogg", "ogv", "webm", "mov" };
	}

	internal static class Pages
	{
		internal static string DisplayTemplatesView = "DesignDisplayTemplates.aspx";

		internal static string DisplayTemplatesCatalog = "/Display Templates/Search";
	}

	internal const int PAUSED_FOR_BACKUP_STATUS_NA = -1;

	internal const int PAUSED_FOR_BACKUP_STATUS_PAUSED = 1;

	internal const int PAUSED_FOR_BACKUP_STATUS_NOT_PAUSED = 0;

	internal const string HelpSearchDatabasePrefix = "WSS_Search_";

	internal const int QueryExceptionEventMaxChars = 1536;

	internal const int QueryTextMaxCharsToLog = 2048;

	internal const string RegistryKeyQuery = "Query";

	internal const string SharePointIsAuthClaimType = "http://sharepoint.microsoft.com/claims/2009/08/isauthenticated";

	private static TimeSpan MaxTimerJobStartTime = TimeSpan.FromMinutes(5.0);

	internal static TimeSpan SearchServiceProvisioningTimeout = TimeSpan.FromMinutes(20.0);

	private static Version s_verCurrentBuild;

	private static Regex regKeyRegex = new Regex("(([^\\\\]+\\\\){6})([-a-fA-F0-9]+)");

	private static Regex regKeyRegexWSS = new Regex("(([^\\\\]+\\\\){7})([-a-fA-F0-9]+)");

	internal static CultureInfo ServerCulture => SPGlobalAdmin.ServerCulture;

	internal static int ServerLanguageLCID
	{
		get
		{
			using SPGlobalAdmin sPGlobalAdmin = new SPGlobalAdmin();
			return sPGlobalAdmin.ServerLanguage.LCID;
		}
	}

	internal static string SearchProviderName
	{
		get
		{
			SPSearchService value = SPFarm.Local.Services.GetValue<SPSearchService>("SPSearch4");
			if (value != null && value.Properties.Contains("SearchProviderName"))
			{
				object obj = value.Properties["SearchProviderName"];
				if (obj != null && obj is string text && text.Trim().Length > 0)
				{
					return text.Trim();
				}
			}
			return null;
		}
	}

	internal static Version CurrentBuildVersion
	{
		get
		{
			if (s_verCurrentBuild == null)
			{
				Version value = new Version(FileVersionInfo.GetVersionInfo(Assembly.GetExecutingAssembly().Location).FileVersion);
				Interlocked.CompareExchange(ref s_verCurrentBuild, value, null);
			}
			return s_verCurrentBuild;
		}
	}

	internal static string DefaultInstallationIndexLocation
	{
		get
		{
			string text = string.Empty;
			using (RegistryKey registryKey = Microsoft.Win32.Registry.LocalMachine.OpenSubKey("Software\\Microsoft\\Shared Tools\\Web Server Extensions\\16.0\\Search\\Setup", RegistryKeyPermissionCheck.ReadSubTree))
			{
				if (registryKey != null)
				{
					text = registryKey.GetValue("DataDirectory") as string;
					text = Path.Combine(text, "Applications");
				}
			}
			return text;
		}
	}

	internal static string DefaultSearchDataDirectoryLocation => Path.Combine(DefaultInstallationIndexLocation, "Search");

	internal static string GlobalDataConfigLocation
	{
		get
		{
			string text = string.Empty;
			using (RegistryKey registryKey = Microsoft.Win32.Registry.LocalMachine.OpenSubKey("Software\\Microsoft\\Shared Tools\\Web Server Extensions\\16.0\\Search\\Setup", RegistryKeyPermissionCheck.ReadSubTree))
			{
				if (registryKey != null)
				{
					text = registryKey.GetValue("DataDirectory") as string;
					text = Path.Combine(text, "Config");
				}
			}
			return text;
		}
	}

	internal static string InstallationLocation
	{
		get
		{
			string result = string.Empty;
			using (RegistryKey registryKey = Microsoft.Win32.Registry.LocalMachine.OpenSubKey("Software\\Microsoft\\Shared Tools\\Web Server Extensions\\16.0\\Search\\Setup", RegistryKeyPermissionCheck.ReadSubTree))
			{
				if (registryKey != null)
				{
					result = registryKey.GetValue("InstallDirectory") as string;
				}
			}
			return result;
		}
	}

	internal static string SystemDrive => Path.GetPathRoot(Environment.SystemDirectory).Substring(0, 1);

	internal static string IPAddress => PreferStaticIPAddress();

	internal static string DefaultDatabaseConnectionString
	{
		get
		{
			string result = null;
			SPWebService contentService = SPWebService.ContentService;
			if (contentService != null)
			{
				SqlConnectionStringBuilder sqlConnectionStringBuilder = new SqlConnectionStringBuilder();
				sqlConnectionStringBuilder.DataSource = contentService.DefaultDatabaseInstance.NormalizedDataSource;
				sqlConnectionStringBuilder.InitialCatalog = "master";
				if (string.IsNullOrEmpty(contentService.DefaultDatabaseUsername))
				{
					sqlConnectionStringBuilder.IntegratedSecurity = true;
				}
				else
				{
					sqlConnectionStringBuilder.IntegratedSecurity = false;
					sqlConnectionStringBuilder.UserID = contentService.DefaultDatabaseUsername;
					sqlConnectionStringBuilder.Password = contentService.DefaultDatabasePassword;
				}
				result = sqlConnectionStringBuilder.ConnectionString;
			}
			return result;
		}
	}

	internal static bool IsSpo()
	{
		return SPFarm.IsSPO;
	}

	internal static bool IsSupportedSearchServerRole(SPServerRole role)
	{
		if (role != SPServerRole.Search && role != SPServerRole.SingleServerFarm && role != SPServerRole.Custom)
		{
			return role == SPServerRole.SingleServer;
		}
		return true;
	}

	internal static SPSearchServiceInstance SelectSearchServiceInstance()
	{
		SPSearchServiceInstance local = SPSearchServiceInstance.Local;
		if (local != null && (IsSpo() || local.Server.Role == SPServerRole.Search || local.Server.Role == SPServerRole.SingleServerFarm))
		{
			return local;
		}
		List<SPSearchServiceInstance> source = SPSearchService.GetService(SPFarm.Local).Instances.OfType<SPSearchServiceInstance>().ToList();
		SPSearchServiceInstance sPSearchServiceInstance = source.FirstOrDefault((SPSearchServiceInstance ssi) => ssi.Server.Role == SPServerRole.Search || ssi.Server.Role == SPServerRole.SingleServerFarm);
		if (sPSearchServiceInstance != null)
		{
			return sPSearchServiceInstance;
		}
		if (!(local != null) || local.Server.Role != SPServerRole.Custom)
		{
			return source.FirstOrDefault((SPSearchServiceInstance ssi) => ssi.Server.Role == SPServerRole.Custom);
		}
		return local;
	}

	internal static string[] GetKeys(string expression)
	{
		if (expression == null)
		{
			return null;
		}
		if (expression.Length == 0)
		{
			return null;
		}
		string[] array = expression.Split(',');
		if (array.Length != 2)
		{
			return null;
		}
		string text = array[0];
		string text2 = array[1];
		if (text == null || text.IndexOf(".", StringComparison.OrdinalIgnoreCase) < 0 || text2 == null || text2.Trim().Length == 0)
		{
			return null;
		}
		array[0] = array[0].Trim();
		array[1] = array[1].Trim();
		return array;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	internal static string ResolveResource(string expression)
	{
		if (expression == null)
		{
			return expression;
		}
		expression = expression.Trim();
		if (expression.Length == 0)
		{
			return expression;
		}
		string text = "$SatelliteResources:";
		int num = expression.IndexOf(text, StringComparison.OrdinalIgnoreCase);
		if (num < 0 || expression.Length <= num + text.Length)
		{
			return expression;
		}
		string expression2 = expression.Substring(num + text.Length);
		string[] keys = GetKeys(expression2);
		if (keys == null)
		{
			return expression;
		}
		string classKey = keys[0];
		string resourceKey = keys[1];
		return SPSatelliteResourceExpressionBuilder.GetResource(classKey, resourceKey);
	}

	internal static void UpdateSearchProviderName(string searchProviderName)
	{
		SPSearchService value = SPFarm.Local.Services.GetValue<SPSearchService>("SPSearch4");
		if (value == null)
		{
			if (!string.IsNullOrEmpty(searchProviderName))
			{
				throw new InvalidOperationException(StringResourceManager.GetString(LocStringId.Administration_NoSearchService));
			}
			return;
		}
		if (value.Properties.Contains("SearchProviderName"))
		{
			string strA = value.Properties["SearchProviderName"] as string;
			if (string.CompareOrdinal(strA, searchProviderName) == 0)
			{
				return;
			}
		}
		ULS.SendTraceTag(1684879729u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Changing {0} on the SPSearchService object's property bag to '{1}'.", "SearchProviderName", (searchProviderName == null) ? "(null)" : searchProviderName.ToString());
		value.Properties["SearchProviderName"] = searchProviderName;
		value.Update();
	}

	internal static bool Equals(List<string> list, List<string> newList)
	{
		if (list == null)
		{
			if (newList != null)
			{
				return newList.Count == 0;
			}
			return true;
		}
		if (newList == null)
		{
			return list.Count == 0;
		}
		if (list.Count != newList.Count)
		{
			return false;
		}
		foreach (string key in list)
		{
			Predicate<string> match = (string value) => value.Equals(key, StringComparison.InvariantCultureIgnoreCase);
			if (!newList.Exists(match))
			{
				return false;
			}
		}
		foreach (string key2 in newList)
		{
			Predicate<string> match2 = (string value) => value.Equals(key2, StringComparison.InvariantCultureIgnoreCase);
			if (!list.Exists(match2))
			{
				return false;
			}
		}
		return true;
	}

	internal static List<T> CopyToList<T>(ICollection<T> keys)
	{
		T[] array = new T[keys.Count];
		keys.CopyTo(array, 0);
		return new List<T>(array);
	}

	internal static bool ServerNameEquals(string name1, string name2)
	{
		return string.Equals(name1, name2, StringComparison.OrdinalIgnoreCase);
	}

	internal static int CombineHashCodes(int h1, int h2)
	{
		return ((h1 << 5) + h1) ^ h2;
	}

	internal static bool ConvertApplicationRegistryBLOB(ISqlSession transactedSqlSession)
	{
		char[] array = null;
		int num = 0;
		using (SqlCommand command = new SqlCommand("SELECT Value, DATALENGTH(BigValue), BigValue FROM dbo.MSSConfiguration WITH(NOLOCK) WHERE Name = N'RegistryBlob'"))
		{
			using SqlDataReader sqlDataReader = transactedSqlSession.ExecuteReader(command);
			if (!sqlDataReader.Read() || sqlDataReader.IsDBNull(0) || sqlDataReader.IsDBNull(1) || sqlDataReader.IsDBNull(2))
			{
				return false;
			}
			num = ((!sqlDataReader.GetSqlInt32(0).IsNull) ? sqlDataReader.GetSqlInt32(0).Value : 0);
			int @int = sqlDataReader.GetInt32(1);
			SqlBinary sqlBinary = sqlDataReader.GetSqlBinary(2);
			if (@int < 1 || sqlBinary.IsNull)
			{
				return false;
			}
			array = Encoding.Unicode.GetChars(sqlBinary.Value);
		}
		if (array == null)
		{
			return true;
		}
		string[] array2 = null;
		string[] array3 = null;
		int[] array4 = null;
		int num2 = array.Length;
		array2 = new string[2] { "\\12.0", "\"SPSearch." };
		array3 = new string[2] { "\\16.0", "\"SPSearch4." };
		array4 = new int[array2.Length];
		CalculateOccurrences(new string[2] { "\\12.0", "\"SPSearch." }, array, ref array4);
		for (int i = 0; i < array2.Length; i++)
		{
			num2 += array4[i] * (array3[i].Length - array2[i].Length);
		}
		char[] array5 = new char[num2];
		Replace(array2, array3, array, array5, ref array4);
		using (SqlCommand sqlCommand = new SqlCommand("UPDATE dbo.MSSConfiguration SET Value=@Value, BigValue=@BigValue, LastModified=@LastModified WHERE Name = N'RegistryBlob'"))
		{
			byte[] bytes = Encoding.Unicode.GetBytes(array5);
			sqlCommand.Parameters.Add("@Value", SqlDbType.Variant).Value = num;
			sqlCommand.Parameters.Add("@BigValue", SqlDbType.Image, bytes.Length).Value = bytes;
			sqlCommand.Parameters.Add("@LastModified", SqlDbType.DateTime).Value = DateTime.UtcNow;
			transactedSqlSession.ExecuteNonQuery(sqlCommand);
		}
		return true;
	}

	internal static bool AssignValueParameter(SqlCommand sqlCommand, object obj)
	{
		string text = obj as string;
		byte[] array = obj as byte[];
		if (obj is int)
		{
			sqlCommand.Parameters.Add("@Value", SqlDbType.Variant).Value = (int)obj;
		}
		else if (text != null)
		{
			sqlCommand.Parameters.Add("@Value", SqlDbType.Variant).Value = text;
		}
		else
		{
			if (array == null)
			{
				return false;
			}
			sqlCommand.Parameters.Add("@Value", SqlDbType.Variant).Value = array;
		}
		return true;
	}

	internal static bool WriteValueToSQL(string stFullValueName, object obj, ISqlSession DBSqlSession, bool needRewrite)
	{
		bool flag = true;
		using (SqlCommand sqlCommand = new SqlCommand("SELECT Value FROM dbo.MSSConfiguration WITH(NOLOCK) WHERE Name = @Name"))
		{
			sqlCommand.Parameters.Add("@Name", SqlDbType.NVarChar).Value = stFullValueName;
			using SqlDataReader sqlDataReader = DBSqlSession.ExecuteReader(sqlCommand);
			if (!sqlDataReader.Read())
			{
				flag = false;
			}
		}
		if (flag)
		{
			if (!needRewrite)
			{
				return true;
			}
			using SqlCommand sqlCommand2 = new SqlCommand("UPDATE dbo.MSSConfiguration SET Value=@Value, LastModified=@LastModified WHERE Name = @Name");
			sqlCommand2.Parameters.Add("@Name", SqlDbType.NVarChar).Value = stFullValueName;
			if (!AssignValueParameter(sqlCommand2, obj))
			{
				return false;
			}
			sqlCommand2.Parameters.Add("@LastModified", SqlDbType.DateTime).Value = DateTime.UtcNow;
			DBSqlSession.ExecuteNonQuery(sqlCommand2);
			DBSqlSession.Commit();
		}
		else
		{
			using SqlCommand sqlCommand3 = new SqlCommand("INSERT INTO dbo.MSSConfiguration(Name,Value,LastModified) VALUES(@Name,@Value,@LastModified)");
			sqlCommand3.Parameters.Add("@Name", SqlDbType.NVarChar).Value = stFullValueName;
			if (!AssignValueParameter(sqlCommand3, obj))
			{
				return false;
			}
			sqlCommand3.Parameters.Add("@LastModified", SqlDbType.DateTime).Value = DateTime.UtcNow;
			DBSqlSession.ExecuteNonQuery(sqlCommand3);
			DBSqlSession.Commit();
		}
		return true;
	}

	internal static bool WriteKeyValuesIntoDB(RegistryKey regKey, string stFullKeyName, ISqlSession DBSqlSession)
	{
		string[] subKeyNames = regKey.GetSubKeyNames();
		foreach (string text in subKeyNames)
		{
			string text2 = stFullKeyName;
			text2 += '\\';
			text2 += text;
			using RegistryKey registryKey = regKey.OpenSubKey(text);
			if (registryKey == null)
			{
				return false;
			}
			if (!WriteKeyValuesIntoDB(registryKey, text2, DBSqlSession))
			{
				return false;
			}
		}
		string[] valueNames = regKey.GetValueNames();
		foreach (string text3 in valueNames)
		{
			string text4 = stFullKeyName;
			text4 += '\\';
			text4 += text3;
			object value = regKey.GetValue(text3);
			if (!WriteValueToSQL(text4, value, DBSqlSession, needRewrite: true))
			{
				return false;
			}
		}
		string stFullValueName = stFullKeyName + '\\';
		if (!WriteValueToSQL(stFullValueName, 0, DBSqlSession, needRewrite: false))
		{
			return false;
		}
		return true;
	}

	[DllImport("kernel32.dll", CharSet = CharSet.Unicode)]
	private static extern uint GetSystemDirectory(StringBuilder lpBuffer, uint uSize);

	public static object GetRegistryValue(string subKey, string value, object defaultValue)
	{
		using RegistryKey registryKey = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, RegistryView.Registry64);
		using (RegistryKey registryKey2 = registryKey.OpenSubKey(Path.Combine("Software\\Microsoft\\Office Server\\16.0\\Search", subKey)))
		{
			if (registryKey2 != null)
			{
				object value2 = registryKey2.GetValue(value);
				if (value2 != null)
				{
					return value2;
				}
			}
		}
		return defaultValue;
	}

	public static string GetRegistryPath(string subKey, string value)
	{
		return Path.Combine("HKEY_LOCAL_MACHINE", "Software\\Microsoft\\Office Server\\16.0\\Search", subKey, value);
	}

	internal static bool ConvertApplicationRegistryBLOBAndPutIntoSearchAdminDB(SqlSession SSPSqlSession, ISqlSession AdminSqlSession, string newGuid)
	{
		using (SqlCommand command = new SqlCommand("SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'MssConfiguration' AND COLUMN_NAME = 'BigValue'"))
		{
			using SqlDataReader sqlDataReader = SSPSqlSession.ExecuteReader(command);
			if (!sqlDataReader.Read())
			{
				return true;
			}
		}
		int num = 16;
		string text = "RegistBlobMD5Sig";
		int num2 = 16;
		char[] array = null;
		int num3 = 0;
		using (SqlCommand command2 = new SqlCommand("SELECT Value, DATALENGTH(BigValue), BigValue FROM dbo.MSSConfiguration WITH(NOLOCK) WHERE Name = N'RegistryBlob'"))
		{
			using SqlDataReader sqlDataReader2 = SSPSqlSession.ExecuteReader(command2);
			if (!sqlDataReader2.Read() || sqlDataReader2.IsDBNull(0) || sqlDataReader2.IsDBNull(1) || sqlDataReader2.IsDBNull(2))
			{
				ULS.SendTraceTag(1684879730u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Finishing the upgrade without doing anything - search application was never created");
				return true;
			}
			num3 = ((!sqlDataReader2.GetSqlInt32(0).IsNull) ? sqlDataReader2.GetSqlInt32(0).Value : 0);
			int @int = sqlDataReader2.GetInt32(1);
			SqlBinary sqlBinary = sqlDataReader2.GetSqlBinary(2);
			if (sqlBinary.Length > num + num2)
			{
				int num4 = 0;
				for (num4 = 0; num4 < num && sqlBinary.Value[num4] == (byte)text[num4]; num4++)
				{
				}
				if (num4 == num)
				{
					byte[] array2 = new byte[sqlBinary.Length - (num + num2)];
					Array.Copy(sqlBinary.Value, num + num2, array2, 0, sqlBinary.Length - (num + num2));
					sqlBinary = new SqlBinary(array2);
				}
			}
			@int = sqlBinary.Length;
			if (@int < 1 || sqlBinary.IsNull)
			{
				return false;
			}
			array = Encoding.Unicode.GetChars(sqlBinary.Value);
		}
		if (array == null)
		{
			return true;
		}
		string[] array3 = null;
		string[] array4 = null;
		int[] array5 = null;
		int num5 = array.Length;
		string firstKey = GetFirstKey(array);
		if (string.IsNullOrEmpty(firstKey))
		{
			return false;
		}
		string text2 = FindGuid(firstKey);
		if (string.IsNullOrEmpty(text2))
		{
			return false;
		}
		array3 = new string[3] { "\\12.0", "\"SPSearch.", text2 };
		array4 = new string[3] { "\\16.0", "\"SPSearch4.", newGuid };
		array5 = new int[array3.Length];
		CalculateOccurrences(new string[2] { "\\12.0", "\"SPSearch." }, array, ref array5);
		for (int i = 0; i < array3.Length; i++)
		{
			num5 += array5[i] * (array4[i].Length - array3[i].Length);
		}
		char[] array6 = new char[num5];
		Replace(array3, array4, array, array6, ref array5);
		using (SqlCommand sqlCommand = new SqlCommand("UPDATE dbo.MSSConfiguration SET Value=@Value, BigValue=@BigValue, LastModified=@LastModified WHERE Name = N'RegistryBlob'"))
		{
			byte[] bytes = Encoding.Unicode.GetBytes(array6);
			sqlCommand.Parameters.Add("@Value", SqlDbType.Variant).Value = num3;
			sqlCommand.Parameters.Add("@BigValue", SqlDbType.Image, bytes.Length).Value = bytes;
			sqlCommand.Parameters.Add("@LastModified", SqlDbType.DateTime).Value = DateTime.UtcNow;
			SSPSqlSession.ExecuteNonQuery(sqlCommand);
		}
		string environmentVariable = Environment.GetEnvironmentVariable("TEMP");
		environmentVariable += "\\RegistryUpgradeTemp.reg";
		if (File.Exists(environmentVariable))
		{
			File.Delete(environmentVariable);
		}
		using (FileStream fileStream = File.Create(environmentVariable))
		{
			byte[] bytes2 = Encoding.Unicode.GetBytes(array6);
			fileStream.Write(bytes2, 0, bytes2.Length);
			fileStream.Close();
		}
		StringBuilder stringBuilder = new StringBuilder(256);
		GetSystemDirectory(stringBuilder, 256u);
		string text3 = stringBuilder.ToString();
		text3 += "\\reg.exe";
		using (Process process = new Process())
		{
			process.StartInfo.Arguments = "IMPORT " + environmentVariable;
			process.StartInfo.FileName = text3;
			process.Start();
			if (!process.WaitForExit(3600000))
			{
				ULS.SendTraceTag(1684879731u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Registry import did not succeed in one hour");
				return false;
			}
		}
		try
		{
			File.Delete(environmentVariable);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1684879732u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Failed to remove temporary registy file : {0}", ex.ToString());
		}
		firstKey = GetFirstKey(array6);
		if (string.IsNullOrEmpty(firstKey))
		{
			return false;
		}
		using (RegistryKey registryKey = Microsoft.Win32.Registry.LocalMachine.OpenSubKey(firstKey))
		{
			if (registryKey == null)
			{
				return false;
			}
			if (!WriteKeyValuesIntoDB(registryKey, firstKey, AdminSqlSession))
			{
				return false;
			}
		}
		string text4 = FindBeforeGuid(firstKey);
		if (string.IsNullOrEmpty(text4))
		{
			return false;
		}
		using (RegistryKey registryKey2 = Microsoft.Win32.Registry.LocalMachine.OpenSubKey(text4, writable: true))
		{
			registryKey2.DeleteSubKeyTree(newGuid);
		}
		return true;
	}

	internal static bool UpgradeSearchApplicationRegistryBlob(ISqlSession AdminSqlSession, string Guid)
	{
		int num = 0;
		string text = "Software\\Microsoft\\Shared Tools\\Web Server Extensions\\12.0\\Search\\Applications\\";
		num = text.Length;
		string text2 = text + Guid;
		string cmdText = string.Format(CultureInfo.InvariantCulture, "update MSSConfiguration set Name = SUBSTRING(Name,{0}+1,LEN(Name)-{0}) where Name like '%{1}%' ", new object[2] { num, text2 });
		using (SqlCommand command = new SqlCommand(cmdText))
		{
			AdminSqlSession.ExecuteNonQuery(command);
		}
		return true;
	}

	internal static void AddNewExtensionIntoExtensionList(ISqlSession AdminSqlSession, string substr, int index, string extension, string project)
	{
		string cmdText = "\r\nIF NOT EXISTS\r\n(\r\n    SELECT TOP 1 * FROM MSSConfiguration WHERE Name LIKE @ProjectName AND Value = @Extension\r\n)\r\nINSERT INTO MSSConfiguration\r\n(\r\n    Name,\r\n    Value,\r\n    LastModified\r\n)\r\nVALUES\r\n(\r\n    @Name,\r\n    @Extension,\r\n    GETUTCDATE()\r\n)";
		using SqlCommand sqlCommand = new SqlCommand(cmdText);
		sqlCommand.Parameters.Add("@ProjectName", "%" + project + "%");
		sqlCommand.Parameters.Add("@Extension", extension);
		sqlCommand.Parameters.Add("@Name", substr + index);
		AdminSqlSession.ExecuteNonQuery(sqlCommand);
	}

	internal static void AddNewExtensionsToExtensionListForProject(ISqlSession AdminSqlSession, string substr, string project, string[] extensions)
	{
		string cmdText = "\r\nSELECT\r\n    ind = SUBSTRING(Name, @SubstringLength+1, LEN(Name) - @SubstringLength)\r\nFROM\r\n    MSSConfiguration\r\nWHERE\r\n    Name LIKE @Substring AND\r\n    LEN(Name) > @SubstringLength\r\n";
		int num = 0;
		using (SqlCommand sqlCommand = new SqlCommand(cmdText))
		{
			sqlCommand.Parameters.Add("@SubstringLength", substr.Length);
			sqlCommand.Parameters.Add("@Substring", substr + "%");
			using SqlDataReader sqlDataReader = AdminSqlSession.ExecuteReader(sqlCommand);
			while (sqlDataReader.Read() && !sqlDataReader.IsDBNull(0))
			{
				if (num < Convert.ToInt32(sqlDataReader.GetString(0)))
				{
					num = Convert.ToInt32(sqlDataReader.GetString(0));
				}
			}
		}
		int num2 = 1;
		foreach (string extension in extensions)
		{
			AddNewExtensionIntoExtensionList(AdminSqlSession, substr, num + num2, extension, project);
			num2++;
		}
	}

	internal static void AddNewExtensionsToExtensionList(ISqlSession AdminSqlSession, string Guid, string[] extensions)
	{
		string substr = Guid + "\\Gather\\Portal_Content\\Extensions\\ExtensionList\\";
		AddNewExtensionsToExtensionListForProject(AdminSqlSession, substr, "Portal_Content", extensions);
	}

	internal static string GetTemporaryStoredProcedureName(string storedProcedureName)
	{
		if (string.IsNullOrEmpty(storedProcedureName))
		{
			throw new ArgumentNullException("storedProcedureName");
		}
		string text = "35500004-0000-0000-0000-000000000000";
		text = text.Replace("-", "");
		return storedProcedureName.Trim() + text;
	}

	internal static SPStoredProcedureVerifier InstantiateSPStoredProcedureVerifier(SPDatabaseSequence database, DatabaseManager databaseManager, SPLog log, int sqlFileTimeout)
	{
		if (database == null)
		{
			throw new ArgumentNullException("database");
		}
		if (databaseManager == null)
		{
			throw new ArgumentNullException("databaseManager");
		}
		if (log == null)
		{
			throw new ArgumentNullException("log");
		}
		StreamReader sqlStreamReader = databaseManager.FetchDatabaseStream();
		return new SPStoredProcedureVerifier(database, log, sqlStreamReader, sqlFileTimeout, refreshTriggerAndView: true);
	}

	internal static void RetrieveIncorrectlyModifiedStoredProcedures(SPDatabaseSequence database, DatabaseManager databaseManager, SPLog log, int commandTimeout)
	{
		SPStoredProcedureVerifier sPStoredProcedureVerifier = InstantiateSPStoredProcedureVerifier(database, databaseManager, log, commandTimeout);
		if (sPStoredProcedureVerifier.RetrieveIncorrectlyModifiedStoredProcedures())
		{
			throw new SPUpgradeException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString(LocStringId.SearchService_InvalidDatabaseObjectUpdate_Description)));
		}
	}

	internal static bool PutBLOBIntoSearchAdminDB(ISqlSession transactedSqlSession)
	{
		int num = 16;
		string text = "RegistBlobMD5Sig";
		int num2 = 16;
		using (SqlCommand command = new SqlCommand("SELECT COLUMN_NAME FROM INFORMATION_SCHEMA.COLUMNS WHERE TABLE_NAME = 'MssConfiguration' AND COLUMN_NAME = 'BigValue'"))
		{
			using SqlDataReader sqlDataReader = transactedSqlSession.ExecuteReader(command);
			if (!sqlDataReader.Read())
			{
				return true;
			}
		}
		char[] array = null;
		using (SqlCommand command2 = new SqlCommand("SELECT Value, DATALENGTH(BigValue), BigValue FROM dbo.MSSConfiguration WITH(NOLOCK) WHERE Name = N'RegistryBlob'"))
		{
			using SqlDataReader sqlDataReader2 = transactedSqlSession.ExecuteReader(command2);
			if (!sqlDataReader2.Read() || sqlDataReader2.IsDBNull(0) || sqlDataReader2.IsDBNull(1) || sqlDataReader2.IsDBNull(2))
			{
				ULS.SendTraceTag(1684889904u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Finishing the upgrade without doing anything - search application was never created");
				return true;
			}
			if (!sqlDataReader2.GetSqlInt32(0).IsNull)
			{
				_ = sqlDataReader2.GetSqlInt32(0).Value;
			}
			int @int = sqlDataReader2.GetInt32(1);
			SqlBinary sqlBinary = sqlDataReader2.GetSqlBinary(2);
			if (sqlBinary.Length > num + num2)
			{
				int num3 = 0;
				for (num3 = 0; num3 < num && sqlBinary.Value[num3] == (byte)text[num3]; num3++)
				{
				}
				if (num3 == num)
				{
					byte[] array2 = new byte[sqlBinary.Length - (num + num2)];
					Array.Copy(sqlBinary.Value, num + num2, array2, 0, sqlBinary.Length - (num + num2));
					sqlBinary = new SqlBinary(array2);
				}
			}
			@int = sqlBinary.Length;
			if (@int < 1 || sqlBinary.IsNull)
			{
				return false;
			}
			array = Encoding.Unicode.GetChars(sqlBinary.Value);
		}
		if (array == null)
		{
			return true;
		}
		string environmentVariable = Environment.GetEnvironmentVariable("TEMP");
		environmentVariable += "\\RegistryUpgradeTemp.reg";
		if (File.Exists(environmentVariable))
		{
			File.Delete(environmentVariable);
		}
		using (FileStream fileStream = File.Create(environmentVariable))
		{
			byte[] bytes = Encoding.Unicode.GetBytes(array);
			fileStream.Write(bytes, 0, bytes.Length);
			fileStream.Close();
		}
		StringBuilder stringBuilder = new StringBuilder(256);
		GetSystemDirectory(stringBuilder, 256u);
		string text2 = stringBuilder.ToString();
		text2 += "\\reg.exe";
		using (Process process = new Process())
		{
			process.StartInfo.Arguments = "IMPORT " + environmentVariable;
			process.StartInfo.FileName = text2;
			process.Start();
			if (!process.WaitForExit(3600000))
			{
				ULS.SendTraceTag(1684889905u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Registry import did not succeed in one hour");
				return false;
			}
		}
		try
		{
			File.Delete(environmentVariable);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1684889906u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Failed to remove temporary registy file : {0}", ex.ToString());
		}
		int i;
		for (i = 0; i < array.Length && array[i] != '['; i++)
		{
		}
		if (i == array.Length)
		{
			return false;
		}
		int j;
		for (j = i + 1; j < array.Length && array[j] != '\\'; j++)
		{
		}
		i = j;
		if (j == array.Length)
		{
			return false;
		}
		StringBuilder stringBuilder2 = new StringBuilder();
		for (j = i + 1; j < array.Length && array[j] != ']'; j++)
		{
			stringBuilder2.Append(array[j]);
		}
		if (j == array.Length)
		{
			return false;
		}
		string text3 = stringBuilder2.ToString();
		using (RegistryKey registryKey = Microsoft.Win32.Registry.LocalMachine.OpenSubKey(text3))
		{
			if (registryKey == null)
			{
				return false;
			}
			if (!WriteKeyValuesIntoDB(registryKey, text3, transactedSqlSession))
			{
				return false;
			}
		}
		string text4 = FindBeforeGuidWSS(text3);
		if (string.IsNullOrEmpty(text4))
		{
			return false;
		}
		using (RegistryKey registryKey2 = Microsoft.Win32.Registry.LocalMachine.OpenSubKey(text4, writable: true))
		{
			string text5 = FindGuidWSS(text3);
			if (string.IsNullOrEmpty(text5))
			{
				return false;
			}
			registryKey2.DeleteSubKeyTree(text5);
		}
		return true;
	}

	internal static void CalculateOccurrences(string[] strings, char[] buffer, ref int[] matchCount)
	{
		Replace(strings, null, buffer, null, ref matchCount);
	}

	internal static int Replace(string[] oldStrings, string[] newStrings, char[] buffer, char[] newBuffer, ref int[] matchCount)
	{
		if (buffer == null)
		{
			throw new ArgumentNullException("buffer");
		}
		if (newStrings != null && newBuffer == null)
		{
			throw new ArgumentNullException("newBuffer");
		}
		if (newStrings != null && oldStrings.Length != newStrings.Length)
		{
			throw new ArgumentOutOfRangeException("newBuffer");
		}
		matchCount = new int[oldStrings.Length];
		for (int i = 0; i < matchCount.Length; i++)
		{
			matchCount[i] = 0;
		}
		int num = buffer.Length;
		int num2 = 0;
		for (int j = 0; j < num; j++)
		{
			bool flag = false;
			char c = buffer[j];
			for (int k = 0; k < oldStrings.Length; k++)
			{
				string text = oldStrings[k];
				if (text[0] != c)
				{
					continue;
				}
				flag = true;
				for (int l = 1; l < text.Length; l++)
				{
					if (text[l] != buffer[j + l])
					{
						flag = false;
						break;
					}
				}
				if (flag)
				{
					matchCount[k]++;
					j += text.Length - 1;
					if (newStrings != null)
					{
						string text2 = newStrings[k];
						text2.CopyTo(0, newBuffer, num2, text2.Length);
						num2 += text2.Length;
					}
					break;
				}
			}
			if (!flag && newStrings != null)
			{
				newBuffer[num2] = c;
				num2++;
			}
		}
		for (int m = 0; m < matchCount.Length; m++)
		{
			ULS.SendTraceTag(1684889907u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Found {0} occurrences of '{1}' to be replaced with '{2}'.", matchCount[m], oldStrings[m], (newStrings == null) ? "?" : newStrings[m]);
		}
		return num2;
	}

	internal static DateTime GetNextDatabaseCleanupTime(int days)
	{
		DateTime dateTime = DateTime.Today.AddDays(days);
		switch (dateTime.DayOfWeek)
		{
		case DayOfWeek.Sunday:
			dateTime = dateTime.AddDays(-1.0);
			break;
		case DayOfWeek.Monday:
			dateTime = dateTime.AddDays(-2.0);
			break;
		case DayOfWeek.Tuesday:
			dateTime = dateTime.AddDays(-3.0);
			break;
		case DayOfWeek.Wednesday:
			dateTime = dateTime.AddDays(3.0);
			break;
		case DayOfWeek.Thursday:
			dateTime = dateTime.AddDays(2.0);
			break;
		case DayOfWeek.Friday:
			dateTime = dateTime.AddDays(1.0);
			break;
		}
		return new DateTime(dateTime.Year, dateTime.Month, dateTime.Day, 2, 0, 0);
	}

	internal static bool ValidateServerCertificate(object sender, X509Certificate certificate, X509Chain chain, SslPolicyErrors sslPolicyErrors)
	{
		if (sslPolicyErrors == SslPolicyErrors.None || sslPolicyErrors == SslPolicyErrors.RemoteCertificateNameMismatch)
		{
			return true;
		}
		return false;
	}

	internal static string NormalizeUri(Uri url)
	{
		StringBuilder stringBuilder = ((!(url.Scheme == Uri.UriSchemeHttp) && !(url.Scheme == Uri.UriSchemeHttps) && !(url.Scheme == Uri.UriSchemeFtp)) ? new StringBuilder(url.ToString()) : new StringBuilder(url.AbsoluteUri));
		if (url.Scheme == Uri.UriSchemeHttp || url.Scheme == Uri.UriSchemeHttps)
		{
			int num = -1;
			int num2 = -1;
			num = stringBuilder.ToString().IndexOf('#', 0);
			num2 = stringBuilder.ToString().IndexOf('?', 0);
			if (num != -1 && num2 < num)
			{
				stringBuilder.Length = num;
			}
			if (stringBuilder.ToString().EndsWith("/allItems.aspx"))
			{
				stringBuilder.Length -= LogsConstants.CWC_URL_ALLITEMS_ASPX;
			}
			else if (stringBuilder.ToString().EndsWith("/default.aspx"))
			{
				stringBuilder.Length -= LogsConstants.CWC_URL_DEFAULT_ASPX;
			}
			else if (stringBuilder.ToString().EndsWith("/default.asp"))
			{
				stringBuilder.Length -= LogsConstants.CWC_URL_DEFAULT_ASP;
			}
			else if (stringBuilder.ToString().EndsWith("/default.html"))
			{
				stringBuilder.Length -= LogsConstants.CWC_URL_DEFAULT_HTML;
			}
			else if (stringBuilder.ToString().EndsWith("/default.htm"))
			{
				stringBuilder.Length -= LogsConstants.CWC_URL_DEFAULT_HTM;
			}
			stringBuilder.Replace(" ", "%20");
		}
		else if (url.Scheme == Uri.UriSchemeFile)
		{
			stringBuilder.Remove(0, Uri.UriSchemeFile.Length + 1);
			stringBuilder.Replace('/', '\\');
		}
		while (stringBuilder.Length > 0 && (stringBuilder.ToString().EndsWith("/") || stringBuilder.ToString().EndsWith("\\")))
		{
			stringBuilder.Length--;
		}
		return stringBuilder.ToString();
	}

	internal static Exception TranslateException(Exception exception)
	{
		ULS.SendTraceTag(1684889908u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "TranslateException: {0}", exception.ToString());
		if (exception is SqlException)
		{
			SqlException ex = exception as SqlException;
			StringBuilder stringBuilder = new StringBuilder();
			stringBuilder.Append(Environment.NewLine);
			stringBuilder.Append("Number: ");
			stringBuilder.Append(ex.Number);
			stringBuilder.Append(Environment.NewLine);
			stringBuilder.Append("State: ");
			stringBuilder.Append(ex.State);
			stringBuilder.Append(Environment.NewLine);
			stringBuilder.Append("LineNumber: ");
			stringBuilder.Append(ex.LineNumber);
			stringBuilder.Append(Environment.NewLine);
			stringBuilder.Append("Source: ");
			stringBuilder.Append(ex.Source);
			stringBuilder.Append(Environment.NewLine);
			stringBuilder.Append("Procedure: ");
			stringBuilder.Append(ex.Procedure);
			stringBuilder.Append(Environment.NewLine);
			stringBuilder.Append(Environment.NewLine);
			for (int i = 0; i < ex.Errors.Count; i++)
			{
				stringBuilder.Append("Error #");
				stringBuilder.Append(i);
				stringBuilder.Append(":");
				stringBuilder.Append(Environment.NewLine);
				stringBuilder.Append(" Message: ");
				stringBuilder.Append(ex.Errors[i].Message);
				stringBuilder.Append(Environment.NewLine);
				stringBuilder.Append(" LineNumber: ");
				stringBuilder.Append(ex.Errors[i].LineNumber);
				stringBuilder.Append(Environment.NewLine);
				stringBuilder.Append(" Source: ");
				stringBuilder.Append(ex.Errors[i].Source);
				stringBuilder.Append(Environment.NewLine);
				stringBuilder.Append(" Procedure: ");
				stringBuilder.Append(ex.Errors[i].Procedure);
				stringBuilder.Append(Environment.NewLine);
				stringBuilder.Append(Environment.NewLine);
			}
			string text = stringBuilder.ToString();
			ULS.SendTraceTag(1684889909u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "TranslateException: '{0}'", text);
			return exception;
		}
		return exception;
	}

	internal static string MakeSqlTraceString(SqlCommand command)
	{
		StringBuilder stringBuilder = new StringBuilder("SQL: ");
		stringBuilder.Append(command.CommandText);
		bool flag = true;
		foreach (SqlParameter parameter in command.Parameters)
		{
			if (parameter.Direction == ParameterDirection.ReturnValue)
			{
				continue;
			}
			if (!flag)
			{
				stringBuilder.Append(", ");
			}
			else
			{
				stringBuilder.Append(' ');
				flag = false;
			}
			if (parameter.Direction == ParameterDirection.Output || parameter.Direction == ParameterDirection.ReturnValue)
			{
				stringBuilder.Append("[out]");
				continue;
			}
			if (parameter.SqlDbType == SqlDbType.Binary || parameter.SqlDbType == SqlDbType.Timestamp || parameter.SqlDbType == SqlDbType.VarBinary || parameter.SqlDbType == SqlDbType.Variant)
			{
				stringBuilder.Append("...");
				continue;
			}
			if (parameter.IsNullable && parameter.Value == null)
			{
				stringBuilder.Append("null");
				continue;
			}
			bool flag2 = parameter.Value is string;
			if (flag2)
			{
				stringBuilder.Append('\'');
			}
			stringBuilder.Append(parameter.Value.ToString());
			if (flag2)
			{
				stringBuilder.Append('\'');
			}
		}
		return stringBuilder.ToString();
	}

	internal static IdentityType GetIdentityType(string account)
	{
		SecurityIdentifier securityIdentifier = (SecurityIdentifier)new NTAccount(account).Translate(typeof(SecurityIdentifier));
		if (securityIdentifier.IsWellKnown(WellKnownSidType.LocalSystemSid))
		{
			return IdentityType.LocalSystem;
		}
		if (securityIdentifier.IsWellKnown(WellKnownSidType.LocalServiceSid))
		{
			return IdentityType.LocalService;
		}
		if (securityIdentifier.IsWellKnown(WellKnownSidType.NetworkServiceSid))
		{
			return IdentityType.NetworkService;
		}
		return IdentityType.SpecificUser;
	}

	internal static SPManagedAccount GetManagedAccount(string managedAccountUserName)
	{
		if (string.IsNullOrEmpty(managedAccountUserName))
		{
			throw new ArgumentNullException("managedAccountUserName");
		}
		IdentityType identityType = GetIdentityType(managedAccountUserName);
		if (identityType == IdentityType.SpecificUser)
		{
			SPFarmManagedAccountCollection sPFarmManagedAccountCollection = new SPFarmManagedAccountCollection(SPFarm.Local);
			return sPFarmManagedAccountCollection[managedAccountUserName];
		}
		return null;
	}

	internal static IdentityType GetPredefinedIdentityType(string identityTypeString)
	{
		return identityTypeString switch
		{
			"NetworkService" => IdentityType.NetworkService, 
			"LocalService" => IdentityType.LocalService, 
			_ => throw new ArgumentException(StringResourceManager.GetString(LocStringId.SPSearch_InvalidPredefinedAccount)), 
		};
	}

	internal static bool CopyIndexFiles(SPSearchServiceInstance searchServiceInstance, string applicationName, string sourceFolder, string targetFolder)
	{
		sourceFolder = Path.Combine(sourceFolder, applicationName);
		DirectoryInfo directoryInfo = new DirectoryInfo(sourceFolder);
		if (!directoryInfo.Exists)
		{
			ULS.SendTraceTag(1684889910u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "CopyIndexFiles: Source directory '{0}' not found for application '{1}'.", directoryInfo.FullName, applicationName);
			return false;
		}
		ULS.SendTraceTag(1684889911u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "CopyIndexFiles: Create target directory '{0}'.", targetFolder);
		DirectoryInfo directoryInfo2 = SPServer.CreateSecureDirectory(targetFolder);
		targetFolder = Path.Combine(targetFolder, applicationName);
		directoryInfo2 = new DirectoryInfo(targetFolder);
		if (directoryInfo2.Exists)
		{
			ULS.SendTraceTag(1684889912u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "CopyIndexFiles: Clean the target application folder '{0}'.", targetFolder);
			directoryInfo2.Delete(recursive: true);
		}
		DirTreeNode dirTreeNode = new DirTreeNode();
		dirTreeNode.Populate(directoryInfo, 100L);
		ULS.SendTraceTag(1684889913u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "CopyIndexFiles: Copy the index files from '{0}' to '{1}'.", directoryInfo.FullName, directoryInfo2.FullName);
		dirTreeNode.CopyTo(targetFolder, bCleanupDestination: true);
		return true;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	internal static void UnprovisionServiceInstance(SPSearchServiceInstance localSearchServiceInstance)
	{
		if (SPServer.LocalServerRole == SPServerRole.SingleServer)
		{
			ULS.SendTraceTag(7905473u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Unexpected usage of SPServerRole.SingleServer detected.  This server role is no longer supported.  Use SPServerRole.SingleServerFarm instead.");
			SPObjectStatus status = localSearchServiceInstance.Status;
			try
			{
				localSearchServiceInstance.Unprovision();
				return;
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1684890160u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "The call to SearchServiceInstance.Unprovision (server '{0}') failed. Setting back to previous status '{1}'. {2}", localSearchServiceInstance.Server.Name, status.ToString(), ex.ToString());
				if (localSearchServiceInstance.Status != status)
				{
					try
					{
						localSearchServiceInstance.Status = status;
						localSearchServiceInstance.Update();
					}
					catch (Exception ex2)
					{
						ULS.SendTraceTag(1684890161u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Failed to restore previous status on the SearchServiceInstance (server '{0}'). {1}", localSearchServiceInstance.Server.Name, ex2.ToString());
					}
				}
				throw ex;
			}
		}
		SPServiceInstanceJobDefinition sPServiceInstanceJobDefinition = new SPServiceInstanceJobDefinition(localSearchServiceInstance, provision: false);
		sPServiceInstanceJobDefinition.Update(ensure: true);
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	internal static void DeployLocalServiceInstance<T>(T localSearchServiceInstance) where T : SPWindowsServiceInstance
	{
		InternalDeployLocalServiceInstance(localSearchServiceInstance);
	}

	internal static SPServiceInstanceJobDefinition InternalDeployLocalServiceInstance<T>(T localSearchServiceInstance) where T : SPWindowsServiceInstance
	{
		SPServiceInstanceJobDefinition sPServiceInstanceJobDefinition = null;
		if (SPServer.LocalServerRole == SPServerRole.SingleServer)
		{
			ULS.SendTraceTag(7905474u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Unexpected usage of SPServerRole.SingleServer detected.  This server role is no longer supported.  Use SPServerRole.SingleServerFarm instead.");
			SPObjectStatus status = localSearchServiceInstance.Status;
			try
			{
				localSearchServiceInstance.Provision();
			}
			catch (Exception ex)
			{
				ULS.SendTraceTag(1684890162u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "The call to SearchServiceInstance.Provision (server '{0}') failed. Setting back to previous status '{1}'. {2}", localSearchServiceInstance.Server.Name, status.ToString(), ex.ToString());
				if (localSearchServiceInstance.Status != status)
				{
					try
					{
						localSearchServiceInstance.Status = status;
						localSearchServiceInstance.Update();
					}
					catch (Exception ex2)
					{
						ULS.SendTraceTag(1684890163u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Failed to restore previous status on the SearchServiceInstance (server '{0}'). {1}", localSearchServiceInstance.Server.Name, ex2.ToString());
					}
				}
				throw;
			}
		}
		else
		{
			sPServiceInstanceJobDefinition = new SPServiceInstanceJobDefinition(localSearchServiceInstance, provision: true);
			sPServiceInstanceJobDefinition.Update(ensure: true);
		}
		return sPServiceInstanceJobDefinition;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	internal static void DeployServiceInstances<T>(T searchService, bool reProvisionLocal) where T : SPService
	{
		SPServer local = SPServer.Local;
		foreach (SPServiceInstance instance in searchService.Instances)
		{
			SPWindowsServiceInstance sPWindowsServiceInstance = instance as SPWindowsServiceInstance;
			if (sPWindowsServiceInstance != null && (reProvisionLocal || instance.Server != local) && sPWindowsServiceInstance.Status == SPObjectStatus.Online)
			{
				SPServiceInstanceJobDefinition sPServiceInstanceJobDefinition = (SPServiceInstanceJobDefinition)sPWindowsServiceInstance.Farm.GetObject(string.Format(CultureInfo.InvariantCulture, "job-service-instance-{0}", new object[1] { sPWindowsServiceInstance.Id.ToString() }), sPWindowsServiceInstance.Farm.TimerService.Id, typeof(SPServiceInstanceJobDefinition));
				if (sPServiceInstanceJobDefinition != null)
				{
					ULS.SendTraceTag(1684890164u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "A provisioning job for the SearchServiceInstance {0} on server '{1}' already exists; skipping.", sPWindowsServiceInstance.Service.Name, sPWindowsServiceInstance.Server.Name);
				}
				else
				{
					ULS.SendTraceTag(1684890165u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Creating provisioning job for the SearchServiceInstance {0} on server '{1}'...", sPWindowsServiceInstance.Service.Name, sPWindowsServiceInstance.Server.Name);
					SPServiceInstanceJobDefinition sPServiceInstanceJobDefinition2 = new SPServiceInstanceJobDefinition(sPWindowsServiceInstance, provision: true);
					sPServiceInstanceJobDefinition2.Update(ensure: true);
				}
			}
		}
	}

	internal static void EnsureFullReadAccess(SPWebApplication webApplication, string username)
	{
		UpdateIgnoreSPUpdatedConcurrencyException("SearchAdminUtils.EnsureFullReadAccess: ensure full read access to webapplication.", delegate
		{
			NonThreadSafeEnsureFullReadAccess(webApplication, username);
		}, delegate
		{
			webApplication = webApplication.Clone() as SPWebApplication;
		});
	}

	private static void NonThreadSafeEnsureFullReadAccess(SPWebApplication webApplication, string username)
	{
		if (webApplication == null)
		{
			throw new ArgumentNullException("webApplication");
		}
		string text = webApplication.GetResponseUri(SPUrlZone.Default).ToString();
		ULS.SendTraceTag(1684890166u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Ensure full read access to the indexing account '{0}' on web application '{1}'.", username, text);
		SPPolicyRole specialRole = webApplication.PolicyRoles.GetSpecialRole(SPPolicyRoleType.FullRead);
		if (specialRole == null)
		{
			ULS.SendTraceTag(1684890167u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Cannot find the '{0}' role on web application '{1}'.", SPPolicyRoleType.FullRead.ToString(), text);
			return;
		}
		if (webApplication.UseClaimsAuthentication)
		{
			username = SPClaimProviderManager.Local.ConvertIdentifierToClaim(username, SPIdentifierTypes.WindowsSamAccountName).ToEncodedString();
		}
		SPPolicy sPPolicy = webApplication.Policies[username];
		if (sPPolicy != null)
		{
			if (sPPolicy.PolicyRoleBindings[specialRole] != null)
			{
				return;
			}
		}
		else
		{
			ULS.SendTraceTag(1684890168u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Adding policy for indexing account '{0}' on web application '{1}' (this policy affects all zones).", username, text);
			sPPolicy = webApplication.Policies.Add(username, SPResource.GetString("PolicySuperReaderName"));
		}
		foreach (SPUrlZone value in Enum.GetValues(typeof(SPUrlZone)))
		{
			if (SystemUserPolicyExists(webApplication, value, username, text))
			{
				return;
			}
		}
		if (!SystemUserPolicyExists(webApplication, (SPUrlZone)(-1), username, text))
		{
			ULS.SendTraceTag(1684890169u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Binding policy to the '{0}' role for indexing account '{1}' on web application '{2}'.", SPPolicyRoleType.FullRead.ToString(), username, text);
			sPPolicy.PolicyRoleBindings.Add(specialRole);
			webApplication.Update();
		}
	}

	internal static bool SystemUserPolicyExists(SPWebApplication webApplication, SPUrlZone zone, string username, string outboundUrl)
	{
		SPPolicyCollection sPPolicyCollection = webApplication.ZonePolicies(zone);
		SPPolicy sPPolicy = sPPolicyCollection[username];
		if (sPPolicy == null)
		{
			return false;
		}
		if (sPPolicy.IsSystemUser)
		{
			ULS.SendTraceTag(1684890416u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "There's a System User policy on zone '{0}' of web application '{1}' for account '{2}'. Hence, we cannot bind the policy to the '{3}' role.", (zone == (SPUrlZone)(-1)) ? "All Zones" : zone.ToString(), outboundUrl, username, SPPolicyRoleType.FullRead.ToString());
			return true;
		}
		return false;
	}

	internal static SecureString SecureStringFromString(string strIn)
	{
		if (strIn == null)
		{
			return null;
		}
		SecureString secureString = new SecureString();
		foreach (char c in strIn)
		{
			secureString.AppendChar(c);
		}
		secureString.MakeReadOnly();
		return secureString;
	}

	internal static string SecureStringToString(SecureString sstrIn)
	{
		if (sstrIn == null)
		{
			return string.Empty;
		}
		IntPtr intPtr = IntPtr.Zero;
		string text = null;
		try
		{
			intPtr = Marshal.SecureStringToBSTR(sstrIn);
			return Marshal.PtrToStringBSTR(intPtr);
		}
		finally
		{
			if (intPtr != IntPtr.Zero)
			{
				Marshal.FreeBSTR(intPtr);
			}
		}
	}

	internal static void LogQueryStringMsgToULS(ULSTraceLevel level, string strMessage, string strParam)
	{
		LogQueryStringMsgToULS(level, strMessage, strParam, bThrow: true);
	}

	internal static void LogQueryStringMsgToULS(ULSTraceLevel level, string strMessage, string strParam, bool bThrow)
	{
		string text = strMessage;
		if (!string.IsNullOrEmpty(strParam))
		{
			text = string.Format(CultureInfo.InvariantCulture, strMessage, new object[1] { strParam });
		}
		ULS.SendTraceTag(0u, ULSCat.msoulscat_SEARCH_Admin, level, "Log Query: {0}", text);
		if (level == ULSTraceLevel.High && bThrow)
		{
			throw new ArgumentException(text);
		}
	}

	internal static long ValidateApplicationPath(string path, long minFreeDiskSpace)
	{
		return ValidateApplicationPath(null, path, minFreeDiskSpace);
	}

	internal static long ValidateApplicationPath(Dictionary<string, long> availableFreeSpacePerDrive, string path, long minFreeDiskSpace)
	{
		if (string.IsNullOrEmpty(path) || path.Trim().Length == 0)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ValidatePath_NoPath));
		}
		path = path.Trim();
		Regex regex = new Regex("^[a-z]\\:(\\\\[^?/:\\\\^*&<>|;'\"]+)+[\\\\]?$", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant);
		if (!regex.IsMatch(path))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ValidatePath_InvalidPath));
		}
		if (path.Length > int.Parse("139", CultureInfo.InvariantCulture))
		{
			throw new ArgumentException(string.Format(StringResourceManager.GetString(LocStringId.ValidatePath_ExceededMaxLocationLength), "139"));
		}
		DriveInfo driveInfo;
		try
		{
			driveInfo = new DriveInfo(path);
		}
		catch (ArgumentException)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ValidatePath_InvalidPath));
		}
		if (!Path.IsPathRooted(path))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ValidatePath_Absolute));
		}
		string pathRoot = Path.GetPathRoot(path);
		if (path.Equals(pathRoot, StringComparison.OrdinalIgnoreCase))
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ValidatePath_DriveRoot));
		}
		long num = 0L;
		if (availableFreeSpacePerDrive == null)
		{
			if (!driveInfo.RootDirectory.Exists)
			{
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.ValidatePath_InvalidPath));
			}
			if (driveInfo.DriveType != DriveType.Fixed)
			{
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.ValidatePath_FixedDrive));
			}
			List<string> list = new List<string>();
			list.Add("NTFS");
			list.Add("ReFS");
			List<string> source = list;
			if (!source.Contains(driveInfo.DriveFormat, StringComparer.OrdinalIgnoreCase))
			{
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.ValidatePath_NTFSorReFS));
			}
			num = driveInfo.AvailableFreeSpace;
		}
		else
		{
			bool flag = false;
			foreach (string key in availableFreeSpacePerDrive.Keys)
			{
				if (string.Equals(key, pathRoot, StringComparison.OrdinalIgnoreCase))
				{
					num = availableFreeSpacePerDrive[key];
					flag = true;
					break;
				}
			}
			if (!flag)
			{
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.ValidatePath_InvalidDrive));
			}
		}
		if (minFreeDiskSpace > 0 && num < minFreeDiskSpace)
		{
			throw new ArgumentException(StringResourceManager.GetString(LocStringId.ValidatePath_InsufficientFreeSpace));
		}
		return num;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	private static string PreferStaticIPAddress()
	{
		string text = null;
		try
		{
			ManagementPath path = new ManagementPath("\\\\.\\root\\cimv2");
			ManagementScope scope = new ManagementScope(path);
			ObjectQuery query = new ObjectQuery("Select * from Win32_NetworkAdapterConfiguration where IPEnabled=TRUE AND DHCPEnabled=FALSE");
			ManagementObjectSearcher ipSearcher = new ManagementObjectSearcher(scope, query);
			text = GetIPAddress(ipSearcher, preferLast: true);
			if (!string.IsNullOrEmpty(text))
			{
				return text;
			}
			query = new ObjectQuery("Select * from Win32_NetworkAdapterConfiguration where IPEnabled=TRUE AND DHCPEnabled=TRUE");
			ManagementObjectSearcher ipSearcher2 = new ManagementObjectSearcher(scope, query);
			text = GetIPAddress(ipSearcher2, preferLast: false);
		}
		catch (UnauthorizedAccessException ex)
		{
			ULS.SendTraceTag(1684890419u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Unable to access WMI. {0}", ex.ToString());
		}
		return text;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	private static string GetIPAddress(ManagementObjectSearcher ipSearcher, bool preferLast)
	{
		ManagementObjectCollection managementObjectCollection = ipSearcher.Get();
		ULS.SendTraceTag(1684890420u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "WMI: Found {0} network adapter(s).", managementObjectCollection.Count);
		foreach (ManagementObject item in managementObjectCollection)
		{
			PropertyData propertyData = item.Properties["IPAddress"];
			if (propertyData.Value == null)
			{
				continue;
			}
			string[] array = (string[])propertyData.Value;
			if (array.Length == 0)
			{
				continue;
			}
			if (preferLast)
			{
				for (int num = array.Length - 1; num >= 0; num--)
				{
					string text = array[num];
					if (text != "0.0.0.0" && !string.IsNullOrEmpty(text))
					{
						return text;
					}
				}
				continue;
			}
			string[] array2 = array;
			foreach (string text2 in array2)
			{
				if (text2 != "0.0.0.0" && !string.IsNullOrEmpty(text2))
				{
					return text2;
				}
			}
		}
		return null;
	}

	internal static bool IsPostSetupConfigurationRunning()
	{
		if (!IsMutexTaken("psconfigui"))
		{
			return IsMutexTaken("psconfig");
		}
		return true;
	}

	private static bool IsMutexTaken(string mutexName)
	{
		Mutex mutex = null;
		try
		{
			mutex = new Mutex(initiallyOwned: false, mutexName);
			if (!mutex.WaitOne(0, exitContext: true))
			{
				ULS.SendTraceTag(1684890421u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "'{0}' is running; skipping all search automatic configuration activities.", mutexName);
				return true;
			}
			mutex.ReleaseMutex();
			return false;
		}
		catch (UnauthorizedAccessException)
		{
			return true;
		}
		finally
		{
			mutex?.Close();
		}
	}

	private static SqlSession GetSqlSession(SPSearchServiceInstance application)
	{
		return application.SearchAdminDatabase.SqlSession;
	}

	private static SqlSession GetSearchSettingsSqlSession(SPSearchServiceInstance application)
	{
		return application.SearchSettingsStoreSqlSession;
	}

	internal static void AddProperty<T>(SPSearchServiceInstance application, string name, T newValue)
	{
		bool gotProperty;
		T propertyEx = GetPropertyEx<T>(GetSqlSession(application), name, out gotProperty);
		if (!gotProperty || !propertyEx.Equals(newValue))
		{
			AddPropertyEx(application, name, newValue);
		}
	}

	private static void AddPropertyEx(SPSearchServiceInstance application, string name, object value)
	{
		ULS.SendTraceTag(1718641456u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "AddProperty: Adding property '{0}' as '{1}'.", name, value);
		try
		{
			using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_AddConfigurationProperty");
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@Name", SqlDbType.NVarChar).Value = name;
			sqlCommand.Parameters.Add("@Value", SqlDbType.Variant).Value = value;
			GetSqlSession(application).ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			if (ex.Errors[0].Number == 2812)
			{
				try
				{
					using SqlCommand sqlCommand2 = new SqlCommand(GetTemporaryStoredProcedureName("dbo.proc_MSS_AddConfigurationProperty"));
					sqlCommand2.CommandType = CommandType.StoredProcedure;
					sqlCommand2.Parameters.Add("@Name", SqlDbType.NVarChar).Value = name;
					sqlCommand2.Parameters.Add("@Value", SqlDbType.Variant).Value = value;
					GetSqlSession(application).ExecuteNonQuery(sqlCommand2);
					return;
				}
				catch (SqlException ex2)
				{
					ULS.SendExceptionTag(1731343667u, ULSCat.msoulscat_SEARCH_Admin, ex2, "Executing temporary Stored Procedure '{0}' threw a Sql exception.", GetTemporaryStoredProcedureName("dbo.proc_MSS_AddConfigurationProperty"));
					throw;
				}
			}
			ULS.SendExceptionTag(1731343668u, ULSCat.msoulscat_SEARCH_Admin, ex, "Executing proc_MSS_AddConfigurationProperty threw a Sql exception.");
			throw;
		}
	}

	internal static void DeleteProperties(SPSearchServiceInstance application, string pattern, List<string> propertiesToKeep)
	{
		string value = string.Empty;
		if (propertiesToKeep != null && propertiesToKeep.Count > 0)
		{
			value = "," + string.Join(",", propertiesToKeep.ToArray()) + ",";
		}
		try
		{
			using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_DeleteConfigurationProperties");
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@Pattern", SqlDbType.NVarChar).Value = pattern;
			sqlCommand.Parameters.Add("@PropertiesToKeep", SqlDbType.NVarChar).Value = value;
			GetSqlSession(application).ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			if (ex.Errors[0].Number == 2812)
			{
				try
				{
					using SqlCommand sqlCommand2 = new SqlCommand(GetTemporaryStoredProcedureName("dbo.proc_MSS_DeleteConfigurationProperties"));
					sqlCommand2.CommandType = CommandType.StoredProcedure;
					sqlCommand2.Parameters.Add("@Pattern", SqlDbType.NVarChar).Value = pattern;
					sqlCommand2.Parameters.Add("@PropertiesToKeep", SqlDbType.NVarChar).Value = value;
					GetSqlSession(application).ExecuteNonQuery(sqlCommand2);
					return;
				}
				catch (SqlException ex2)
				{
					ULS.SendExceptionTag(1731343669u, ULSCat.msoulscat_SEARCH_Admin, ex2, "Executing temporary Stored Procedure '{0}' threw a Sql exception.", GetTemporaryStoredProcedureName("dbo.proc_MSS_DeleteConfigurationProperties"));
					throw;
				}
			}
			ULS.SendExceptionTag(1731343670u, ULSCat.msoulscat_SEARCH_Admin, ex, "Executing proc_MSS_DeleteConfigurationProperties threw a Sql exception.");
			throw;
		}
	}

	internal static void DeleteProperty(SPSearchServiceInstance application, string name)
	{
		try
		{
			using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_DeleteConfigurationProperty");
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@Name", SqlDbType.NVarChar).Value = name;
			GetSqlSession(application).ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			if (ex.Errors[0].Number == 2812)
			{
				try
				{
					using SqlCommand sqlCommand2 = new SqlCommand(GetTemporaryStoredProcedureName("dbo.proc_MSS_DeleteConfigurationProperty"));
					sqlCommand2.CommandType = CommandType.StoredProcedure;
					sqlCommand2.Parameters.Add("@Name", SqlDbType.NVarChar).Value = name;
					GetSqlSession(application).ExecuteNonQuery(sqlCommand2);
					return;
				}
				catch (SqlException ex2)
				{
					ULS.SendExceptionTag(1731343671u, ULSCat.msoulscat_SEARCH_Admin, ex2, "Executing temporary Stored Procedure '{0}' threw a Sql exception.", GetTemporaryStoredProcedureName("dbo.proc_MSS_DeleteConfigurationProperty"));
					throw;
				}
			}
			ULS.SendExceptionTag(1731343672u, ULSCat.msoulscat_SEARCH_Admin, ex, "Executing proc_MSS_DeleteConfigurationProperty threw a Sql exception.");
			throw;
		}
	}

	private static void SetProperty(SqlSession sqlSession, string name, object value)
	{
		try
		{
			using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_SetConfigurationProperty");
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@Name", SqlDbType.NVarChar).Value = name;
			sqlCommand.Parameters.Add("@Value", SqlDbType.Variant).Value = value;
			sqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			if (ex.Errors[0].Number == 2812)
			{
				try
				{
					using SqlCommand sqlCommand2 = new SqlCommand(GetTemporaryStoredProcedureName("dbo.proc_MSS_SetConfigurationProperty"));
					sqlCommand2.CommandType = CommandType.StoredProcedure;
					sqlCommand2.Parameters.Add("@Name", SqlDbType.NVarChar).Value = name;
					sqlCommand2.Parameters.Add("@Value", SqlDbType.Variant).Value = value;
					sqlSession.ExecuteNonQuery(sqlCommand2);
					return;
				}
				catch (SqlException ex2)
				{
					ULS.SendExceptionTag(1731343673u, ULSCat.msoulscat_SEARCH_Admin, ex2, "Executing temporary Stored Procedure '{0}' threw a Sql exception.", GetTemporaryStoredProcedureName("dbo.proc_MSS_SetConfigurationProperty"));
					throw;
				}
			}
			ULS.SendExceptionTag(1731343713u, ULSCat.msoulscat_SEARCH_Admin, ex, "Executing proc_MSS_SetConfigurationProperty threw a Sql exception.");
			throw;
		}
	}

	private static T GetProperty<T>(SqlSession sqlSession, string name, T defaultValue)
	{
		return GetPropertyEx(sqlSession, name, defaultValue, checkReturnType: true);
	}

	private static T GetPropertyEx<T>(SqlSession sqlSession, string name, T defaultValue, bool checkReturnType)
	{
		bool gotProperty;
		T propertyEx = GetPropertyEx<T>(sqlSession, name, out gotProperty);
		if (!gotProperty || (checkReturnType && propertyEx.GetType() != typeof(T)))
		{
			return defaultValue;
		}
		return propertyEx;
	}

	private static T GetPropertyEx<T>(SqlSession sqlSession, string name, out bool gotProperty)
	{
		object obj = null;
		try
		{
			using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetConfigurationProperty");
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@Name", SqlDbType.NVarChar).Value = name;
			sqlCommand.Parameters.Add("@Value", SqlDbType.Variant);
			sqlCommand.Parameters["@Value"].Direction = ParameterDirection.Output;
			sqlSession.ExecuteNonQuery(sqlCommand);
			obj = sqlCommand.Parameters["@Value"].Value;
		}
		catch (SqlException ex)
		{
			if (ex.Errors[0].Number != 2812)
			{
				ULS.SendExceptionTag(1731343715u, ULSCat.msoulscat_SEARCH_Admin, ex, "Executing proc_MSS_GetConfigurationProperty threw a Sql exception.");
				throw;
			}
			try
			{
				using SqlCommand sqlCommand2 = new SqlCommand(GetTemporaryStoredProcedureName("dbo.proc_MSS_GetConfigurationProperty"));
				sqlCommand2.CommandType = CommandType.StoredProcedure;
				sqlCommand2.Parameters.Add("@Name", SqlDbType.NVarChar).Value = name;
				sqlCommand2.Parameters.Add("@Value", SqlDbType.Variant);
				sqlCommand2.Parameters["@Value"].Direction = ParameterDirection.Output;
				sqlSession.ExecuteNonQuery(sqlCommand2);
				obj = sqlCommand2.Parameters["@Value"].Value;
			}
			catch (SqlException ex2)
			{
				ULS.SendExceptionTag(1731343714u, ULSCat.msoulscat_SEARCH_Admin, ex2, "Executing temporary Stored Procedure '{0}' threw a Sql exception.", GetTemporaryStoredProcedureName("dbo.proc_MSS_GetConfigurationProperty"));
				throw;
			}
		}
		if (obj == null || Convert.IsDBNull(obj))
		{
			gotProperty = false;
			return default(T);
		}
		gotProperty = true;
		return (T)obj;
	}

	internal static void AddStringProperty(SPSearchServiceInstance application, string name, string newValue)
	{
		newValue = ((newValue != null) ? newValue.Trim() : string.Empty);
		bool gotProperty;
		string propertyEx = GetPropertyEx<string>(GetSqlSession(application), name, out gotProperty);
		if (!gotProperty || !newValue.Equals(propertyEx, StringComparison.OrdinalIgnoreCase))
		{
			AddPropertyEx(application, name, newValue);
		}
	}

	internal static string GetStringProperty(SPSearchServiceInstance application, string name)
	{
		return GetProperty(GetSqlSession(application), name, string.Empty);
	}

	internal static string GetStringProperty(SqlSession sqlSession, string name)
	{
		return GetProperty(sqlSession, name, string.Empty);
	}

	internal static string GetStringProperty(SPSearchServiceInstance application, string name, string defaultValue)
	{
		return GetProperty(GetSqlSession(application), name, defaultValue);
	}

	internal static bool TryGetStringProperty(SPSearchServiceInstance application, string name, ref string strVal)
	{
		bool gotProperty;
		string propertyEx = GetPropertyEx<string>(GetSqlSession(application), name, out gotProperty);
		if (gotProperty)
		{
			strVal = propertyEx;
		}
		return gotProperty;
	}

	internal static bool TryGetGuidProperty(SPSearchServiceInstance application, string name, ref Guid guidVal)
	{
		guidVal = GetPropertyEx<Guid>(GetSqlSession(application), name, out var gotProperty);
		return gotProperty;
	}

	internal static void SetStringProperty(SPSearchServiceInstance application, string name, string newValue)
	{
		SetStringProperty(GetSqlSession(application), name, newValue);
	}

	internal static void SetStringProperty(SqlSession sqlSession, string name, string newValue)
	{
		newValue = ((newValue != null) ? newValue.Trim() : string.Empty);
		string property = GetProperty(sqlSession, name, string.Empty);
		if (!newValue.Equals(property, StringComparison.InvariantCultureIgnoreCase))
		{
			ULS.SendTraceTag(1684890673u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "SetStringProperty: Changing property '{0}' from '{1}' to '{2}'.", name, property, newValue);
			SetProperty(sqlSession, name, newValue);
		}
	}

	internal static void SetGuidProperty(SPSearchServiceInstance application, string name, Guid newValue)
	{
		SetGuidProperty(GetSqlSession(application), name, newValue);
	}

	internal static void SetGuidProperty(SqlSession sqlSession, string name, Guid newValue)
	{
		Guid property = GetProperty(sqlSession, name, Guid.Empty);
		if (!newValue.Equals(property))
		{
			ULS.SendTraceTag(6903701u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "SetGuidProperty: Changing property '{0}' from '{1}' to '{2}'.", name, property, newValue);
			SetProperty(sqlSession, name, newValue);
		}
	}

	internal static void AddDateTimeProperty(SPSearchServiceInstance application, string name, DateTime newValue)
	{
		AddProperty(application, name, newValue);
	}

	internal static DateTime GetDateTimeProperty(SPSearchServiceInstance application, string name, DateTime defaultValue)
	{
		return GetProperty(GetSqlSession(application), name, defaultValue);
	}

	internal static bool TryGetDateTimeProperty(SPSearchServiceInstance application, string name, ref DateTime dateVal)
	{
		bool gotProperty;
		DateTime propertyEx = GetPropertyEx<DateTime>(GetSqlSession(application), name, out gotProperty);
		if (gotProperty)
		{
			dateVal = propertyEx;
		}
		return gotProperty;
	}

	internal static void SetDateTimeProperty(SPSearchServiceInstance application, string name, DateTime newValue)
	{
		SetProperty(GetSqlSession(application), name, newValue);
	}

	internal static void AddIntegerProperty(SPSearchServiceInstance application, string name, int newValue)
	{
		AddProperty(application, name, newValue);
	}

	internal static int GetIntegerProperty(SPSearchServiceInstance application, string name, int defaultValue)
	{
		return GetProperty(GetSqlSession(application), name, defaultValue);
	}

	internal static bool TryGetIntegerProperty(SPSearchServiceInstance application, string name, ref int intVal)
	{
		bool gotProperty;
		int propertyEx = GetPropertyEx<int>(GetSqlSession(application), name, out gotProperty);
		if (gotProperty)
		{
			intVal = propertyEx;
		}
		return gotProperty;
	}

	internal static void SetIntegerProperty(SPSearchServiceInstance application, string name, int newValue)
	{
		SetProperty(GetSqlSession(application), name, newValue);
	}

	internal static float GetFloatProperty(SPSearchServiceInstance application, string name, float defaultValue)
	{
		return GetPropertyEx(GetSqlSession(application), name, defaultValue, checkReturnType: false);
	}

	internal static bool TryGetFloatProperty(SPSearchServiceInstance application, string name, ref float floatVal)
	{
		bool gotProperty;
		float propertyEx = GetPropertyEx<float>(GetSqlSession(application), name, out gotProperty);
		if (gotProperty)
		{
			floatVal = propertyEx;
		}
		return gotProperty;
	}

	internal static void SetFloatProperty(SPSearchServiceInstance application, string name, float newValue)
	{
		SetProperty(GetSqlSession(application), name, newValue);
	}

	internal static bool GetBoolProperty(SPSearchServiceInstance application, string name)
	{
		return GetBoolProperty(application, name, defaultValue: false);
	}

	internal static bool GetBoolProperty(SPSearchServiceInstance application, string name, bool defaultValue)
	{
		return GetProperty(GetSqlSession(application), name, defaultValue);
	}

	internal static bool TryGetBoolProperty(SPSearchServiceInstance application, string name, ref bool boolVal)
	{
		bool gotProperty;
		bool propertyEx = GetPropertyEx<bool>(GetSqlSession(application), name, out gotProperty);
		if (gotProperty)
		{
			boolVal = propertyEx;
		}
		return gotProperty;
	}

	internal static void SetBoolProperty(SPSearchServiceInstance application, string name, bool newValue)
	{
		SetProperty(GetSqlSession(application), name, newValue);
	}

	internal static void TryGetBoolPropertyList(SPSearchServiceInstance application, string name, ref List<bool> boolList)
	{
		List<bool> propertyList = GetPropertyList<bool>(application, name);
		if (propertyList.Count != 0)
		{
			boolList = propertyList;
		}
	}

	internal static void AddByteProperty(SPSearchServiceInstance application, string name, byte newValue)
	{
		AddProperty(application, name, newValue);
	}

	internal static byte GetByteProperty(SPSearchServiceInstance application, string name, out bool gotProperty)
	{
		return GetPropertyEx<byte>(GetSqlSession(application), name, out gotProperty);
	}

	internal static bool TryGetByteProperty(SPSearchServiceInstance application, string name, ref byte byteVal)
	{
		bool gotProperty;
		byte propertyEx = GetPropertyEx<byte>(GetSqlSession(application), name, out gotProperty);
		if (gotProperty)
		{
			byteVal = propertyEx;
		}
		return gotProperty;
	}

	internal static void SetPropertyList<T>(SPSearchServiceInstance application, string name, List<T> propertyList)
	{
		DeleteProperties(application, name, null);
		if (propertyList != null)
		{
			for (int i = 0; i < propertyList.Count; i++)
			{
				AddProperty(application, name + '_' + i, propertyList[i]);
			}
		}
	}

	internal static void SetPropertyArray<T>(SPSearchServiceInstance application, string name, T[] propertyArray)
	{
		DeleteProperties(application, name, null);
		if (propertyArray != null)
		{
			for (int i = 0; i < propertyArray.Length; i++)
			{
				AddProperty(application, name + '_' + i, propertyArray[i]);
			}
		}
	}

	internal static List<T> GetPropertyList<T>(SPSearchServiceInstance application, string name)
	{
		List<T> list = new List<T>();
		int num = 0;
		while (true)
		{
			bool gotProperty;
			T propertyEx = GetPropertyEx<T>(GetSqlSession(application), name + '_' + num, out gotProperty);
			if (!gotProperty)
			{
				break;
			}
			list.Add(propertyEx);
			num++;
		}
		return list;
	}

	internal static void TryGetStringPropertyList(SPSearchServiceInstance application, string name, ref List<string> strList)
	{
		List<string> propertyList = GetPropertyList<string>(application, name);
		if (propertyList.Count != 0)
		{
			strList = propertyList;
		}
	}

	internal static void TryGetIntegerPropertyList(SPSearchServiceInstance application, string name, ref List<int> intList)
	{
		List<int> propertyList = GetPropertyList<int>(application, name);
		if (propertyList.Count != 0)
		{
			intList = propertyList;
		}
	}

	internal static void TryGetBytePropertyList(SPSearchServiceInstance application, string name, ref List<byte> byteList)
	{
		List<byte> propertyList = GetPropertyList<byte>(application, name);
		if (propertyList.Count != 0)
		{
			byteList = propertyList;
		}
	}

	internal static void TryGetGuidPropertyList(SPSearchServiceInstance application, string name, ref List<Guid> guidList)
	{
		List<Guid> propertyList = GetPropertyList<Guid>(application, name);
		if (propertyList.Count != 0)
		{
			guidList = propertyList;
		}
	}

	internal static bool TryGetDictionaryProperty<TKey, TValue>(SPSearchServiceInstance application, string name, ref Dictionary<TKey, TValue> dictionaryVal)
	{
		bool gotProperty;
		string propertyEx = GetPropertyEx<string>(GetSqlSession(application), name, out gotProperty);
		if (gotProperty)
		{
			dictionaryVal = SerializationHelper.Deserialize<Dictionary<TKey, TValue>>(propertyEx);
		}
		return gotProperty;
	}

	internal static void SetDictionaryProperty<TKey, TValue>(SPSearchServiceInstance application, string name, Dictionary<TKey, TValue> newValue)
	{
		string value = SerializationHelper.Serialize(newValue);
		SetProperty(GetSqlSession(application), name, value);
	}

	internal static void TryGetSPEncryptedStringProperty(SPSearchServiceInstance application, string name, ref SPEncryptedString encryptedString)
	{
		List<byte> byteList = null;
		TryGetBytePropertyList(application, name, ref byteList);
		if (byteList != null && byteList.Count > 0)
		{
			SPEncryptedString sPEncryptedString = new SPEncryptedString(null, application);
			sPEncryptedString.UpdateSecureStringValue(SPSecureString.FromString(BytesToString(byteList.ToArray())));
			encryptedString = sPEncryptedString;
		}
	}

	private static void VerifyServiceInstanceOnline(SPWindowsServiceInstance serviceInstance)
	{
		SPWindowsServiceInstance sPWindowsServiceInstance = serviceInstance.Clone() as SPWindowsServiceInstance;
		if (sPWindowsServiceInstance == null || sPWindowsServiceInstance.Status != SPObjectStatus.Online)
		{
			ULS.SendTraceTag(7893011u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "Provisioning of service instance '{0}' failed.", serviceInstance.Service.Name);
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetStringWithCultureInfo(LocStringId.SearchServiceInstanceProvisioning_InstanceProvisioningFailed, CultureInfo.CurrentCulture), new object[1] { serviceInstance.Server.Name }));
		}
	}

	internal static bool RefreshIndexerPropertyInMSSConfiguration(SPSearchServiceInstance indexServiceInstance)
	{
		bool flag = false;
		string text = GetStringProperty(indexServiceInstance, "indexer");
		if (indexServiceInstance == null)
		{
			if (!string.IsNullOrEmpty(text))
			{
				ULS.SendTraceTag(1684890928u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "A Search Service Instance is not assigned to application '{0}'. Changing the Indexer property in MSSConfiguration from '{1}' to '{2}'.", indexServiceInstance.DisplayName, text, string.Empty);
				text = string.Empty;
				flag = true;
			}
		}
		else if (string.Compare(text, indexServiceInstance.Server.Address, StringComparison.InvariantCultureIgnoreCase) != 0)
		{
			ULS.SendTraceTag(1684890929u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Search Service Instance on server '{0}' is assigned to application '{1}'. Changing the Indexer property in MSSConfiguration from '{2}' to '{3}'.", indexServiceInstance.Server.Address, indexServiceInstance.DisplayName, text, indexServiceInstance.Server.Address);
			text = indexServiceInstance.Server.Address;
			flag = true;
		}
		if (flag)
		{
			SetStringProperty(indexServiceInstance, "indexer", text);
		}
		return flag;
	}

	internal static string AppendQueryStringParameterToUrl(string strUrl, string key, string value)
	{
		strUrl = ((strUrl.IndexOf('?') != -1) ? (strUrl + "&") : (strUrl + "?"));
		strUrl = strUrl + SPHttpUtility.UrlKeyValueEncode(key) + "=" + SPHttpUtility.UrlKeyValueEncode(value);
		return strUrl;
	}

	internal static void InstallConnectionStrings(SPSearchService service)
	{
		IDictionary dictionary = new HybridDictionary(caseInsensitive: true);
		foreach (SPServiceInstance instance in service.Instances)
		{
			SPSearchServiceInstance sPSearchServiceInstance = instance as SPSearchServiceInstance;
			if (sPSearchServiceInstance != null)
			{
				dictionary[sPSearchServiceInstance.ApplicationName] = false;
				if (!(sPSearchServiceInstance.SearchDatabase == null) && (sPSearchServiceInstance.SearchDatabase.Status == SPObjectStatus.Online || sPSearchServiceInstance.SearchDatabase.Status == SPObjectStatus.Upgrading) && !(sPSearchServiceInstance.ApplicationName == Guid.Empty.ToString()))
				{
					dictionary[sPSearchServiceInstance.ApplicationName] = true;
					ApplicationRegistry.InstallConnectionStrings(sPSearchServiceInstance, sPSearchServiceInstance.ApplicationName);
				}
			}
		}
		new ApplicationsRegistry("Software\\Microsoft\\Shared Tools\\Web Server Extensions\\16.0\\Search").UnprovisionStaleApplications(dictionary);
	}

	internal static bool IsValidUserLogon(string username, SecureString password)
	{
		try
		{
			SPFarm.ValidateLogonAccount(ref username, password);
			return true;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1684890930u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Ignoring this exception since it simply identifies the logon information for account '{0}' as invalid. {1}", username, ex.ToString());
			return false;
		}
	}

	internal static string MakeConnectionString(string server, string database, string username, string password)
	{
		SqlConnectionStringBuilder sqlConnectionStringBuilder = new SqlConnectionStringBuilder();
		sqlConnectionStringBuilder.DataSource = server;
		sqlConnectionStringBuilder.InitialCatalog = database;
		if (string.IsNullOrEmpty(username))
		{
			sqlConnectionStringBuilder.IntegratedSecurity = true;
		}
		else
		{
			sqlConnectionStringBuilder.IntegratedSecurity = false;
			sqlConnectionStringBuilder.UserID = username;
			sqlConnectionStringBuilder.Password = (string.IsNullOrEmpty(password) ? string.Empty : password);
		}
		return sqlConnectionStringBuilder.ConnectionString;
	}

	internal static string LogExceptionAndMakeShortErrorMessage(Exception exceptionCaught)
	{
		if (exceptionCaught is SqlException)
		{
			SqlException sqle = exceptionCaught as SqlException;
			LogSqlException(sqle);
		}
		else if (exceptionCaught != null)
		{
			ULS.SendTraceTag(1684890931u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, exceptionCaught.ToString());
		}
		return string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.InputErrorText), new object[1] { exceptionCaught.Message });
	}

	private static void LogSqlException(SqlException sqle)
	{
		ULS.SendTraceTag(1684890932u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "********** SQL exception thrown - Start dump **********");
		ULS.SendTraceTag(1684890933u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SqlException Info - Source: " + sqle.Source + "\nNumber: " + sqle.Number.ToString(CultureInfo.InvariantCulture) + "\nState: " + sqle.State.ToString(CultureInfo.InvariantCulture) + "\nClass: " + sqle.Class.ToString(CultureInfo.InvariantCulture) + "\nServer: " + sqle.Server + "\nMessage: " + sqle.Message + "\nProcedure: " + sqle.Procedure + "\nLine: " + sqle.LineNumber.ToString(CultureInfo.InvariantCulture));
		ULS.SendTraceTag(1684890934u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "********** SQL exception thrown - End dump **********");
	}

	internal static string GetGathererStatusString(int status)
	{
		return status switch
		{
			0 => "IDLE", 
			1 => "CRAWL_IN_PROGRESS", 
			2 => "PAUSED", 
			3 => "THROTTLED", 
			4 => "RECOVERING", 
			5 => "SHUTDOWN", 
			6 => "CRAWLING_INCREMENTALLY", 
			7 => "PROCESSING_NOTIFICATIONS", 
			8 => "CRAWL_STOPPING", 
			10 => "DELETE_IN_PROGRESS", 
			_ => "Unknown", 
		};
	}

	internal static string GetCentralAdministrationUrl()
	{
		SPAlternateUrl responseUrl = SPAdministrationWebApplication.Local.AlternateUrls.GetResponseUrl(SPUrlZone.Default);
		if (responseUrl != null && responseUrl.Uri != null)
		{
			return responseUrl.Uri.ToString();
		}
		return string.Empty;
	}

	internal static string ConvertDiskSpace(long spaceInBytes)
	{
		int num = 0;
		long num2 = spaceInBytes / 1024;
		while (num2 > 1000)
		{
			num2 /= 1024;
			num++;
		}
		string text = string.Empty;
		if (num == 0)
		{
			text = StringResourceManager.GetString(LocStringId.S2AdminWebPart_Kilobyte_Label);
		}
		else if (num == 1)
		{
			text = StringResourceManager.GetString(LocStringId.S2AdminWebPart_Megabyte_Label);
		}
		else if (num == 2)
		{
			text = StringResourceManager.GetString(LocStringId.S2AdminWebPart_Gigabyte_Label);
		}
		else if (num >= 3)
		{
			text = StringResourceManager.GetString(LocStringId.S2AdminWebPart_Terabyte_Label);
		}
		return num2.ToString(NumberFormatInfo.CurrentInfo) + text;
	}

	internal static string GetDefaultDBServer()
	{
		if (SPWebService.ContentService == null || SPWebService.ContentService.DefaultDatabaseInstance == null)
		{
			return string.Empty;
		}
		return SPWebService.ContentService.DefaultDatabaseInstance.NormalizedDataSource;
	}

	private static string GetFirstKey(char[] buffer)
	{
		int i;
		for (i = 0; i < buffer.Length && buffer[i] != '['; i++)
		{
		}
		if (i == buffer.Length)
		{
			return null;
		}
		int j;
		for (j = i + 1; j < buffer.Length && buffer[j] != '\\'; j++)
		{
		}
		i = j;
		if (j == buffer.Length)
		{
			return null;
		}
		StringBuilder stringBuilder = new StringBuilder();
		for (j = i + 1; j < buffer.Length && buffer[j] != ']'; j++)
		{
			stringBuilder.Append(buffer[j]);
		}
		if (j == buffer.Length)
		{
			return null;
		}
		return stringBuilder.ToString();
	}

	private static string FindGuid(string registryKey)
	{
		Match match = regKeyRegex.Match(registryKey);
		if (match.Success)
		{
			return match.Groups[3].Value;
		}
		return null;
	}

	private static string FindBeforeGuid(string registryKey)
	{
		Match match = regKeyRegex.Match(registryKey);
		if (match.Success)
		{
			return match.Groups[1].Value;
		}
		return null;
	}

	private static string FindGuidWSS(string registryKey)
	{
		Match match = regKeyRegexWSS.Match(registryKey);
		if (match.Success)
		{
			return match.Groups[3].Value;
		}
		return null;
	}

	private static string FindBeforeGuidWSS(string registryKey)
	{
		Match match = regKeyRegexWSS.Match(registryKey);
		if (match.Success)
		{
			return match.Groups[1].Value;
		}
		return null;
	}

	internal static string GetSanitizedStringForSql(string original)
	{
		return original.Replace("'", "''");
	}

	internal static bool IsNullOrEmptyString(string stringToCheck)
	{
		if (stringToCheck == null || stringToCheck.Trim().Length == 0)
		{
			return true;
		}
		return false;
	}

	internal static string BytesToString(byte[] data)
	{
		if (data == null)
		{
			return string.Empty;
		}
		StringBuilder stringBuilder = new StringBuilder();
		foreach (byte b in data)
		{
			stringBuilder.AppendFormat(CultureInfo.InvariantCulture, b.ToString("X2", CultureInfo.InvariantCulture));
		}
		return stringBuilder.ToString();
	}

	internal static byte[] StringToBytes(string text)
	{
		if (string.IsNullOrEmpty(text) || text.Length == 0)
		{
			return null;
		}
		int num = text.Length / 2;
		if (num * 2 != text.Length)
		{
			throw new ArgumentNullException("text");
		}
		byte[] array = new byte[num];
		for (int i = 0; i < num; i++)
		{
			array[i] = Convert.ToByte(text.Substring(i * 2, 2), 16);
		}
		return array;
	}

	internal static void UpdateIgnoreSPUpdatedConcurrencyException(string description, SearchAdminUtilsUpdateDelegate updateDelegate, SearchAdminUtilsRefreshObjectDelegate refreshObjectDelegate)
	{
		if (IsNullOrEmptyString(description))
		{
			throw new ArgumentNullException("description");
		}
		if (updateDelegate == null)
		{
			throw new ArgumentNullException("updateDelegate");
		}
		if (refreshObjectDelegate == null)
		{
			throw new ArgumentNullException("refreshObjectDelegate");
		}
		int num = 3;
		while (num > 0)
		{
			num--;
			try
			{
				updateDelegate();
				break;
			}
			catch (SPUpdatedConcurrencyException ex)
			{
				if (num == 0)
				{
					ULS.SendExceptionTag(1684890936u, ULSCat.msoulscat_SEARCH_Admin, ex, description + ": failed to update after retried. Throw SPUpdatedConcurrencyException.");
					throw;
				}
				ULS.SendTraceTag(1684890937u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, description + ": Ignore SPUpdatedConcurrencyException and will try again.");
				refreshObjectDelegate();
			}
		}
	}

	internal static void StartServiceInstanceProvisioning<T>(IEnumerable<T> instances) where T : SPServiceInstance
	{
		foreach (T instance in instances)
		{
			T current = instance;
			if (current.Status == SPObjectStatus.Online)
			{
				ULS.SendTraceTag(1684891184u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "StarthServiceInstanceProvisioning: {0} is alredy provisioned on {1}.", typeof(T).ToString(), current.Server.Name);
			}
			else
			{
				ULS.SendTraceTag(1684891185u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "StartServiceInstanceProvisioning: Creating timer job to provision {0} on {1}.", typeof(T).ToString(), current.Server.Name);
				SPServiceInstanceJobDefinition sPServiceInstanceJobDefinition = new SPServiceInstanceJobDefinition(current, provision: true);
				sPServiceInstanceJobDefinition.Update(ensure: true);
			}
		}
	}

	internal static void CompleteSearchServiceInstanceProvisioning(ICollection<SPSearchServiceInstance> instances, UpdateProgressDelegate UpdateProgress)
	{
		int count = instances.Count;
		int num = 0;
		DateTime now = DateTime.Now;
		while (num != count)
		{
			num = 0;
			foreach (SPSearchServiceInstance instance in instances)
			{
				SPSearchServiceInstance sPSearchServiceInstance = instance.Clone() as SPSearchServiceInstance;
				if (sPSearchServiceInstance == null)
				{
					string message = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetStringWithCultureInfo(LocStringId.SearchServiceInstanceProvisioning_SearchServiceInstanceDeleted, CultureInfo.CurrentCulture), new object[1] { instance.Server.Name });
					throw new InvalidOperationException(message);
				}
				if (sPSearchServiceInstance.Status == SPObjectStatus.Online)
				{
					num++;
				}
				else if (sPSearchServiceInstance.Status != SPObjectStatus.Provisioning)
				{
					string message2 = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetStringWithCultureInfo(LocStringId.SearchServiceInstanceProvisioning_InstanceProvisioningFailed, CultureInfo.CurrentCulture), new object[1] { instance.Server.Name });
					throw new InvalidOperationException(message2);
				}
			}
			double totalSeconds = (DateTime.Now - now).TotalSeconds;
			if (totalSeconds > 300.0)
			{
				string stringWithCultureInfo = StringResourceManager.GetStringWithCultureInfo(LocStringId.SearchServiceInstanceProvisioning_InstancesProvisioningTimeout, CultureInfo.CurrentCulture);
				throw new TimeoutException(stringWithCultureInfo);
			}
			UpdateProgress(100 * num / count);
			Thread.Sleep(5000);
		}
	}

	internal static List<T> GetServiceInstancesOnServers<T>(IEnumerable<string> servers, string notFoundMessage) where T : SPServiceInstance
	{
		List<T> list = new List<T>();
		foreach (string server in servers)
		{
			SPServer sPServer = GetSPServer(server);
			if (sPServer == null)
			{
				string message = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetStringWithCultureInfo(LocStringId.NoServer, CultureInfo.CurrentCulture), new object[1] { server });
				throw new ArgumentException(message);
			}
			T value = sPServer.ServiceInstances.GetValue<T>();
			if (value == null)
			{
				string message2 = string.Format(CultureInfo.CurrentCulture, notFoundMessage, new object[1] { server });
				throw new ArgumentException(message2);
			}
			list.Add(value);
		}
		return list;
	}

	internal static T GetServiceInstanceOnServer<T>(string serverName) where T : SPServiceInstance
	{
		List<T> serviceInstancesOnServers = GetServiceInstancesOnServers<T>(new string[1] { serverName }, "Could not find the ServiceInstance in server " + serverName);
		return serviceInstancesOnServers.FirstOrDefault();
	}

	internal static T GetServiceInstanceOnServer<T>(Guid serverId) where T : SPServiceInstance
	{
		SPServer sPServer = GetSPServer(serverId);
		T value = sPServer.ServiceInstances.GetValue<T>();
		if (value == null)
		{
			string message = string.Format(CultureInfo.CurrentCulture, "ServiceInstance not found in Server : {0}", new object[1] { sPServer.Name });
			throw new ArgumentException(message);
		}
		return value;
	}

	internal static void StartServiceInstance(SPWindowsServiceInstance serviceInstance)
	{
		StartServiceInstance(serviceInstance, force: false);
	}

	internal static void StartServiceInstance(SPWindowsServiceInstance serviceInstance, bool force)
	{
		if (force || serviceInstance.Status != SPObjectStatus.Online)
		{
			EnsureServiceInstanceOnline(serviceInstance);
		}
		else
		{
			ULS.SendTraceTag(1127050u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, CreateServiceInstanceOnlineLogMessage(serviceInstance));
		}
	}

	private static string CreateServiceInstanceOnlineLogMessage(SPWindowsServiceInstance serviceInstance)
	{
		return $"Service Instance [ {serviceInstance.TypeName} ] in box {serviceInstance.Server.Name} is already online, no need to start it.";
	}

	internal static void EnsureServiceInstanceOnline(SPWindowsServiceInstance serviceInstance)
	{
		ULS.SendTraceTag(1127051u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Starting Service Instance [{0}] in box {1}", serviceInstance.TypeName, serviceInstance.Server.Name);
		SPServiceInstanceJobDefinition sPServiceInstanceJobDefinition = InternalDeployLocalServiceInstance(serviceInstance);
		if (sPServiceInstanceJobDefinition != null)
		{
			VerifyProvisioningJobNotDisabled(serviceInstance, sPServiceInstanceJobDefinition);
			sPServiceInstanceJobDefinition.WaitForSharepointJob();
		}
		VerifyServiceInstanceOnline(serviceInstance);
	}

	private static void VerifyProvisioningJobNotDisabled(SPWindowsServiceInstance serviceInstance, SPServiceInstanceJobDefinition provisioningJob)
	{
		if (provisioningJob.IsDisabled)
		{
			ULS.SendTraceTag(1684890677u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Timer job for provisioning the search service {0} on {1} is disabled", serviceInstance.Service.Name, serviceInstance.Server.Name);
			throw new InvalidOperationException(StringResourceManager.GetStringWithCultureInfo(LocStringId.SPSearch_SearchServiceProvisioningTimerJobDisabledErrorText, CultureInfo.CurrentCulture));
		}
	}

	internal static SPServer GetSPServer(string serverName)
	{
		if (string.IsNullOrWhiteSpace(serverName))
		{
			return null;
		}
		SPServer value = SPServer.Local.Farm.Servers.GetValue<SPServer>(serverName);
		if (value == null)
		{
			ULS.SendTraceTag(1127052u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unable to find server {0}", serverName);
			return null;
		}
		return value;
	}

	internal static SPServer GetSPServer(Guid serverId)
	{
		if (serverId == Guid.Empty)
		{
			return null;
		}
		SPServer value = SPServer.Local.Farm.Servers.GetValue<SPServer>(serverId);
		if (value == null)
		{
			ULS.SendTraceTag(1127053u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Unable to find server with id : {0}", serverId);
			return null;
		}
		return value;
	}

	internal static void StartSearchServiceInstanceOnServer(string serverName)
	{
		StartSearchServiceInstanceOnServer(serverName, force: false);
	}

	internal static void StartSearchServiceInstanceOnServer(string serverName, bool force)
	{
		SPSearchServiceInstance serviceInstanceOnServer = GetServiceInstanceOnServer<SPSearchServiceInstance>(serverName);
		StartServiceInstance(serviceInstanceOnServer, force);
	}

	public static string ConvertToLink(string fullUrl)
	{
		string result = fullUrl;
		if (fullUrl.ToCharArray()[0] == '\\')
		{
			result = "file:" + fullUrl.Replace('\\', '/');
		}
		return result;
	}

	public static bool CanUseAsLink(string fullUrl)
	{
		bool result = true;
		try
		{
			Uri uri = new Uri(fullUrl);
			if (uri.Scheme != Uri.UriSchemeFile && uri.Scheme != Uri.UriSchemeFtp && uri.Scheme != Uri.UriSchemeGopher && uri.Scheme != Uri.UriSchemeHttp && uri.Scheme != Uri.UriSchemeHttps && uri.Scheme != Uri.UriSchemeMailto && uri.Scheme != Uri.UriSchemeNews && uri.Scheme != Uri.UriSchemeNntp)
			{
				result = false;
			}
		}
		catch (UriFormatException)
		{
			result = false;
		}
		return result;
	}

	internal static string UrlPathEncode(string url)
	{
		if (url.StartsWith("http://", StringComparison.OrdinalIgnoreCase) || url.StartsWith("https://", StringComparison.OrdinalIgnoreCase) || url.StartsWith("ftp://", StringComparison.OrdinalIgnoreCase))
		{
			url = SPHttpUtility.UrlPathEncode(url, allowHashParameter: true, encodeUnicodeCharacters: true);
		}
		return url;
	}

	internal static bool ClassifyException<T>(Exception ex) where T : class
	{
		if (ex is T)
		{
			return true;
		}
		if (ex is FaultException<ExceptionDetail> ex2 && string.Equals(ex2.Detail.Type, typeof(T).ToString(), StringComparison.Ordinal))
		{
			return true;
		}
		return false;
	}

	internal static List<string> ParseCSVLine(string line)
	{
		List<string> list = new List<string>();
		char[] array = line.ToCharArray();
		string text = string.Empty;
		bool flag = false;
		for (int i = 0; i < line.Length; i++)
		{
			if (!flag && string.IsNullOrEmpty(text))
			{
				if (char.IsWhiteSpace(array[i]))
				{
					continue;
				}
				if (array[i] == '"')
				{
					flag = true;
					continue;
				}
			}
			if (flag && array[i] == '"')
			{
				if (i + 1 >= line.Length || array[i + 1] != '"')
				{
					if (i + 1 >= line.Length || array[i + 1] == ',')
					{
						flag = false;
						continue;
					}
					return null;
				}
				i++;
			}
			if (flag || array[i] != ',')
			{
				text += array[i];
				continue;
			}
			text = text.Trim();
			list.Add(text);
			text = string.Empty;
		}
		text = text.Trim();
		list.Add(text);
		return list;
	}

	internal static string GetCurrentUserName()
	{
		return Thread.CurrentPrincipal.Identity.Name;
	}

	internal static bool IsImsAnonymousAccess()
	{
		bool result = true;
		IPrincipal currentPrincipal = Thread.CurrentPrincipal;
		if (currentPrincipal != null && currentPrincipal.Identity != null)
		{
			if (currentPrincipal.Identity is WindowsIdentity windowsIdentity)
			{
				result = windowsIdentity.IsAnonymous;
			}
			if (currentPrincipal is IClaimsPrincipal claimsPrincipal)
			{
				foreach (IClaimsIdentity identity in claimsPrincipal.Identities)
				{
					foreach (Claim claim in identity.Claims)
					{
						if (string.Compare("http://sharepoint.microsoft.com/claims/2009/08/isauthenticated", claim.ClaimType, StringComparison.Ordinal) == 0)
						{
							bool result2 = false;
							if (bool.TryParse(claim.Value, out result2))
							{
								return !result2;
							}
						}
					}
				}
			}
		}
		return result;
	}
}
