using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Data.SqlTypes;
using System.Diagnostics;
using System.Globalization;
using System.IO;
using System.Linq;
using System.Management;
using System.Net;
using System.Net.Security;
using System.Net.Sockets;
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
using System.Web;
using Microsoft.Ceres.CoreServices.Services.HealthCheck;
using Microsoft.IdentityModel.Claims;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Internal.UI;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.Backup;
using Microsoft.SharePoint.Administration.Claims;
using Microsoft.SharePoint.Search;
using Microsoft.SharePoint.Search.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Upgrade;
using Microsoft.SharePoint.Utilities;
using Microsoft.Win32;

namespace Microsoft.Office.Server.Search.Administration;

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

		internal static string ResultTypes = ManageResultTypes.pageUrl;

		internal static string DisplayTemplatesCatalog = "/Display Templates/Search";
	}

	internal const int PAUSED_FOR_BACKUP_STATUS_NA = -1;

	internal const int PAUSED_FOR_BACKUP_STATUS_PAUSED = 1;

	internal const int PAUSED_FOR_BACKUP_STATUS_NOT_PAUSED = 0;

	internal const string HelpSearchDatabasePrefix = "WSS_Search_";

	internal const string SearchCenterLiteTemplate = "SRCHCENTERLITE";

	internal const string SearchCenterTemplate = "SRCHCEN";

	internal const string SearchApplicationParameterName = "appid";

	internal const int QueryExceptionEventMaxChars = 1536;

	internal const int QueryTextMaxCharsToLog = 2048;

	internal const string RegistryKeyQuery = "Query";

	internal const string SharePointIsAuthClaimType = "http://sharepoint.microsoft.com/claims/2009/08/isauthenticated";

	private static TimeSpan MaxTimerJobStartTime = TimeSpan.FromMinutes(5.0);

	internal static TimeSpan SearchServiceProvisioningTimeout = TimeSpan.FromMinutes(20.0);

	private static Version s_verCurrentBuild;

	private static Regex regKeyRegex = new Regex("(([^\\\\]+\\\\){6})([-a-fA-F0-9]+)");

	private static Regex regKeyRegexWSS = new Regex("(([^\\\\]+\\\\){7})([-a-fA-F0-9]+)");

	internal static readonly int[] QueryLanguages = new int[51]
	{
		1025, 1093, 1026, 1027, 2052, 1028, 1050, 1029, 1030, 1043,
		1033, 1035, 1036, 1031, 1032, 1095, 1037, 1081, 1038, 1039,
		1057, 1040, 1041, 1099, 1042, 1062, 1063, 1086, 1100, 1102,
		1044, 1045, 1046, 2070, 1094, 1048, 1049, 3098, 2074, 1051,
		1060, 3082, 2058, 1053, 1097, 1098, 1054, 1055, 1058, 1056,
		1066
	};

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
			using (RegistryKey registryKey = Registry.LocalMachine.OpenSubKey("Software\\Microsoft\\Office Server\\16.0\\Search\\Setup", RegistryKeyPermissionCheck.ReadSubTree))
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
			using (RegistryKey registryKey = Registry.LocalMachine.OpenSubKey("Software\\Microsoft\\Office Server\\16.0\\Search\\Setup", RegistryKeyPermissionCheck.ReadSubTree))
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
			using (RegistryKey registryKey = Registry.LocalMachine.OpenSubKey("Software\\Microsoft\\Office Server\\16.0\\Search\\Setup", RegistryKeyPermissionCheck.ReadSubTree))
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

	internal static SearchServiceInstance SelectSearchServiceInstance()
	{
		SearchServiceInstance local = SearchServiceInstance.Local;
		if (local != null && (IsSpo() || local.Server.Role == SPServerRole.Search || local.Server.Role == SPServerRole.SingleServerFarm))
		{
			return local;
		}
		List<SearchServiceInstance> source = SearchService.GetService(SPFarm.Local).Instances.OfType<SearchServiceInstance>().ToList();
		SearchServiceInstance searchServiceInstance = source.FirstOrDefault((SearchServiceInstance ssi) => ssi.Server.Role == SPServerRole.Search || ssi.Server.Role == SPServerRole.SingleServerFarm);
		if (searchServiceInstance != null)
		{
			return searchServiceInstance;
		}
		if (!(local != null) || local.Server.Role != SPServerRole.Custom)
		{
			return source.FirstOrDefault((SearchServiceInstance ssi) => ssi.Server.Role == SPServerRole.Custom);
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
				throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_NoSearchService));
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
		int[] matchCount = null;
		int num2 = array.Length;
		CalculateOccurrences(new string[4]
		{
			"\\12.0",
			"\"OSearch.",
			Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Configuration_DefaultContentSource_Name_inpreviousversion),
			Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Configuration_DefaultContentSource_Name)
		}, array, ref matchCount);
		if (matchCount[matchCount.Length - 1] > 0)
		{
			array2 = new string[2] { "\\12.0", "\"OSearch." };
			array3 = new string[2] { "\\16.0", "\"OSearch16." };
		}
		else
		{
			array2 = new string[3]
			{
				"\\12.0",
				"\"OSearch.",
				Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Configuration_DefaultContentSource_Name_inpreviousversion)
			};
			array3 = new string[3]
			{
				"\\16.0",
				"\"OSearch16.",
				Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Configuration_DefaultContentSource_Name)
			};
		}
		for (int i = 0; i < array2.Length; i++)
		{
			num2 += matchCount[i] * (array3[i].Length - array2[i].Length);
		}
		char[] array4 = new char[num2];
		Replace(array2, array3, array, array4, ref matchCount);
		using (SqlCommand sqlCommand = new SqlCommand("UPDATE dbo.MSSConfiguration SET Value=@Value, BigValue=@BigValue, LastModified=@LastModified WHERE Name = N'RegistryBlob'"))
		{
			byte[] bytes = Encoding.Unicode.GetBytes(array4);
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
		int[] matchCount = null;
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
		CalculateOccurrences(new string[5]
		{
			"\\12.0",
			"\"OSearch.",
			text2,
			Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Configuration_DefaultContentSource_Name_inpreviousversion),
			Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Configuration_DefaultContentSource_Name)
		}, array, ref matchCount);
		if (matchCount[matchCount.Length - 1] > 0)
		{
			array3 = new string[3] { "\\12.0", "\"OSearch.", text2 };
			array4 = new string[3] { "\\16.0", "\"OSearch16.", newGuid };
		}
		else
		{
			array3 = new string[4]
			{
				"\\12.0",
				"\"OSearch.",
				text2,
				Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Configuration_DefaultContentSource_Name_inpreviousversion)
			};
			array4 = new string[4]
			{
				"\\16.0",
				"\"OSearch16.",
				newGuid,
				Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Configuration_DefaultContentSource_Name)
			};
		}
		for (int i = 0; i < array3.Length; i++)
		{
			num5 += matchCount[i] * (array4[i].Length - array3[i].Length);
		}
		char[] array5 = new char[num5];
		Replace(array3, array4, array, array5, ref matchCount);
		using (SqlCommand sqlCommand = new SqlCommand("UPDATE dbo.MSSConfiguration SET Value=@Value, BigValue=@BigValue, LastModified=@LastModified WHERE Name = N'RegistryBlob'"))
		{
			byte[] bytes = Encoding.Unicode.GetBytes(array5);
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
			byte[] bytes2 = Encoding.Unicode.GetBytes(array5);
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
		firstKey = GetFirstKey(array5);
		if (string.IsNullOrEmpty(firstKey))
		{
			return false;
		}
		using (RegistryKey registryKey = Registry.LocalMachine.OpenSubKey(firstKey))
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
		using (RegistryKey registryKey2 = Registry.LocalMachine.OpenSubKey(text4, writable: true))
		{
			registryKey2.DeleteSubKeyTree(newGuid);
		}
		return true;
	}

	internal static bool UpgradeSearchApplicationRegistryBlob(ISqlSession AdminSqlSession, string Guid)
	{
		int num = 0;
		string text = "Software\\Microsoft\\Office Server\\16.0\\Search\\Applications\\";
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
		string text = "0FF1CE16-0000-0000-0000-000000000000";
		text = text.Replace("-", "");
		return storedProcedureName.Trim() + text;
	}

	internal static SPStoredProcedureVerifier InstantiateSPStoredProcedureVerifier(SPDatabaseSequence database, Microsoft.Office.Server.Search.Administration.DatabaseManager databaseManager, SPLog log, int sqlFileTimeout)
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

	internal static void RetrieveIncorrectlyModifiedStoredProcedures(SPDatabaseSequence database, Microsoft.Office.Server.Search.Administration.DatabaseManager databaseManager, SPLog log, int commandTimeout)
	{
		SPStoredProcedureVerifier sPStoredProcedureVerifier = InstantiateSPStoredProcedureVerifier(database, databaseManager, log, commandTimeout);
		if (sPStoredProcedureVerifier.RetrieveIncorrectlyModifiedStoredProcedures())
		{
			throw new SPUpgradeException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchService_InvalidDatabaseObjectUpdate_Description)));
		}
	}

	internal static bool TryParse<T>(string keyName, IDictionary<string, object> searchAppProps, ref T ssaProperty, Type ssaPropertyType)
	{
		Type type = null;
		bool result = false;
		if (searchAppProps.TryGetValue(keyName, out var value))
		{
			if (value != null)
			{
				type = value.GetType();
				if (!type.Equals(ssaPropertyType))
				{
					ULS.SendTraceTag(1684879733u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Warning: In TryParse: Key:'{0}' has unexpected value type (Expected:'{1}' Actual: '{2}') .", keyName, ssaPropertyType.ToString(), type.ToString());
					throw new InvalidOperationException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SPSearchServiceInstance_TypeCheckError_Description), new object[3]
					{
						keyName,
						ssaPropertyType.ToString(),
						type.ToString()
					}));
				}
				ssaProperty = (T)value;
				result = true;
			}
			ULS.SendTraceTag(1684879734u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Exiting TryParse: Key:'{0}' Value:'{1}'.", keyName, (value == null) ? "(null)" : value.ToString());
		}
		else
		{
			ULS.SendTraceTag(1684879735u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Exiting TryParse: Key:'{0}' doesn't exist in getSharedProperties dictionary.", keyName);
		}
		return result;
	}

	internal static Attribute GetAttribute(Type classType, Type attributeType)
	{
		object[] customAttributes = classType.GetCustomAttributes(attributeType, inherit: false);
		if (customAttributes == null || customAttributes.Length == 0)
		{
			throw new AttributeException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.NoAttributeErrorMessage), new object[2] { attributeType.Name, classType.FullName }));
		}
		if (customAttributes.Length > 1)
		{
			throw new AttributeException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DuplicateAttributeErrorMessage), new object[2] { attributeType.Name, classType.FullName }));
		}
		return (Attribute)customAttributes[0];
	}

	internal static void HandleLoggingForCompatibilityMismatch(SearchServiceApplication application, SearchComponent component, Dictionary<SearchDatabase, TriState> incompatibleDatabaseDictionary, string serverName)
	{
		if (application == null || incompatibleDatabaseDictionary == null)
		{
			return;
		}
		ULS.SendTraceTag(1702323762u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Synchronization of the search component: {0} belonging to the search application {1} has failed on the server {2} because of compatibility breaking schema change(s) with one or more databases. For more details see below", component.Name, application.Name, serverName);
		foreach (SearchDatabase key in incompatibleDatabaseDictionary.Keys)
		{
			TriState triState = incompatibleDatabaseDictionary[key];
			ULS.SendTraceTag(1702323763u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Incompatible Database Name: {0} on server: {1} , Failure Cause: {2}", key.Name, key.Server.DisplayName, (triState == TriState.False) ? Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.IncompatibleSearchDBUpgradeRequired) : Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.IncompatibleSearchDBPatchingRequired));
			ULS.SendMappedEventTag(1702323764u, ULSEvent.eventLowDownTimeOSSSynchronizationFailed, component.Name, application.Name, serverName, key.Name, key.Server.DisplayName, (triState == TriState.False) ? Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.IncompatibleSearchDBUpgradeRequired) : Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.IncompatibleSearchDBPatchingRequired));
		}
	}

	internal static bool ExtractAndValidateUrls(string urls, ref List<string> urlList, bool isContentDistributor)
	{
		if (urlList == null)
		{
			urlList = new List<string>();
		}
		if (IsNullOrEmptyString(urls))
		{
			return false;
		}
		urls = urls.Trim();
		string[] array = urls.Split(';');
		string pattern = "(^(\\w|\\.|\\-)+):(\\b[0-9]{1,5}\\b)";
		string pattern2 = "(^(\\w|\\.|\\-)+)://([^/].+):(\\b[0-9]{1,5}\\b)";
		Regex regex = new Regex(pattern, RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant);
		Regex regex2 = new Regex(pattern2, RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant);
		string[] array2 = array;
		foreach (string text in array2)
		{
			if (text == null)
			{
				continue;
			}
			string text2 = text.Trim();
			if (text2.Length == 0)
			{
				continue;
			}
			if (isContentDistributor)
			{
				if (!regex.IsMatch(text2))
				{
					return false;
				}
			}
			else if (!regex2.IsMatch(text2))
			{
				return false;
			}
			urlList.Add(text2);
		}
		return true;
	}

	internal static bool PackUrls(List<string> urlList, out string resultString, char delim)
	{
		resultString = string.Empty;
		if (urlList == null || urlList.Count == 0)
		{
			return false;
		}
		StringBuilder stringBuilder = new StringBuilder();
		foreach (string url in urlList)
		{
			stringBuilder.Append(url);
			stringBuilder.Append(delim);
		}
		stringBuilder.Remove(stringBuilder.Length - 1, 1);
		resultString = stringBuilder.ToString();
		return true;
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
		using (RegistryKey registryKey = Registry.LocalMachine.OpenSubKey(text3))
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
		using (RegistryKey registryKey2 = Registry.LocalMachine.OpenSubKey(text4, writable: true))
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
				stringBuilder.Length -= Microsoft.Office.Server.Search.Administration.LogsConstants.CWC_URL_ALLITEMS_ASPX;
			}
			else if (stringBuilder.ToString().EndsWith("/default.aspx"))
			{
				stringBuilder.Length -= Microsoft.Office.Server.Search.Administration.LogsConstants.CWC_URL_DEFAULT_ASPX;
			}
			else if (stringBuilder.ToString().EndsWith("/default.asp"))
			{
				stringBuilder.Length -= Microsoft.Office.Server.Search.Administration.LogsConstants.CWC_URL_DEFAULT_ASP;
			}
			else if (stringBuilder.ToString().EndsWith("/default.html"))
			{
				stringBuilder.Length -= Microsoft.Office.Server.Search.Administration.LogsConstants.CWC_URL_DEFAULT_HTML;
			}
			else if (stringBuilder.ToString().EndsWith("/default.htm"))
			{
				stringBuilder.Length -= Microsoft.Office.Server.Search.Administration.LogsConstants.CWC_URL_DEFAULT_HTM;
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
			_ => throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SPSearch_InvalidPredefinedAccount)), 
		};
	}

	internal static bool CopyIndexFiles(SearchServiceInstance searchServiceInstance, string applicationName, string sourceFolder, string targetFolder)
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
		Microsoft.Office.Server.Search.Administration.DirTreeNode dirTreeNode = new Microsoft.Office.Server.Search.Administration.DirTreeNode();
		dirTreeNode.Populate(directoryInfo, 100L);
		ULS.SendTraceTag(1684889913u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "CopyIndexFiles: Copy the index files from '{0}' to '{1}'.", directoryInfo.FullName, directoryInfo2.FullName);
		dirTreeNode.CopyTo(targetFolder, bCleanupDestination: true);
		return true;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	internal static void UnprovisionServiceInstance(SearchServiceInstance localSearchServiceInstance)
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
			throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ValidatePath_NoPath));
		}
		path = path.Trim();
		Regex regex = new Regex("^[a-z]\\:(\\\\[^?/:\\\\^*&<>|;'\"]+)+[\\\\]?$", RegexOptions.IgnoreCase | RegexOptions.Compiled | RegexOptions.CultureInvariant);
		if (!regex.IsMatch(path))
		{
			throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ValidatePath_InvalidPath));
		}
		if (path.Length > int.Parse("139", CultureInfo.InvariantCulture))
		{
			throw new ArgumentException(string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ValidatePath_ExceededMaxLocationLength), "139"));
		}
		DriveInfo driveInfo;
		try
		{
			driveInfo = new DriveInfo(path);
		}
		catch (ArgumentException)
		{
			throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ValidatePath_InvalidPath));
		}
		if (!Path.IsPathRooted(path))
		{
			throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ValidatePath_Absolute));
		}
		string pathRoot = Path.GetPathRoot(path);
		if (path.Equals(pathRoot, StringComparison.OrdinalIgnoreCase))
		{
			throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ValidatePath_DriveRoot));
		}
		long num = 0L;
		if (availableFreeSpacePerDrive == null)
		{
			if (!driveInfo.RootDirectory.Exists)
			{
				throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ValidatePath_InvalidPath));
			}
			if (driveInfo.DriveType != DriveType.Fixed)
			{
				throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ValidatePath_FixedDrive));
			}
			List<string> list = new List<string>();
			list.Add("NTFS");
			list.Add("ReFS");
			List<string> source = list;
			if (!source.Contains(driveInfo.DriveFormat, StringComparer.OrdinalIgnoreCase))
			{
				throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ValidatePath_NTFSorReFS));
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
				throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ValidatePath_InvalidDrive));
			}
		}
		if (minFreeDiskSpace > 0 && num < minFreeDiskSpace)
		{
			throw new ArgumentException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ValidatePath_InsufficientFreeSpace));
		}
		return num;
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	internal static string GetMarkup(string htmlPrefixMarkup, bool useDescription, object dataItem, string category)
	{
		return GetMarkup(htmlPrefixMarkup, useDescription, dataItem, category, Guid.Empty, readOnlyMode: false);
	}

	[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
	internal static string GetMarkup(string htmlPrefixMarkup, bool useDescription, object dataItem, string category, Guid applicationId, bool readOnlyMode)
	{
		if (!(dataItem is SiteMapNode siteMapNode))
		{
			return string.Empty;
		}
		string text = siteMapNode["sku"];
		if (text != null)
		{
			bool flag = false;
			string[] array = text.Split(',');
			string[] array2 = array;
			foreach (string text2 in array2)
			{
				string strA = text2.Trim();
				if (string.Compare(strA, "MSS", StringComparison.OrdinalIgnoreCase) == 0)
				{
					if (IsMSSSKU())
					{
						flag = true;
						break;
					}
				}
				else if (string.Compare(strA, "MSSx", StringComparison.OrdinalIgnoreCase) == 0)
				{
					if (IsMSSExpressSKU())
					{
						flag = true;
						break;
					}
				}
				else if (string.Compare(strA, "MOSS", StringComparison.OrdinalIgnoreCase) == 0)
				{
					if (IsMOSSSKU())
					{
						flag = true;
						break;
					}
				}
				else if (string.Compare(strA, "MOSSEnterprise", StringComparison.OrdinalIgnoreCase) == 0)
				{
					if (IsMOSSEnterpriseSKU())
					{
						flag = true;
						break;
					}
				}
				else if (string.Compare(strA, "NonSPF", StringComparison.OrdinalIgnoreCase) == 0 && !IsSPFSKU())
				{
					flag = true;
					break;
				}
			}
			if (!flag)
			{
				return string.Empty;
			}
		}
		string text3 = siteMapNode["category"];
		if (text3 == null)
		{
			return string.Empty;
		}
		if (!string.Equals(text3, category, StringComparison.OrdinalIgnoreCase))
		{
			return string.Empty;
		}
		if (SearchHelper.IsSearchSKU)
		{
			string text4 = siteMapNode["showInSearchSKU"];
			if (text4 != null && string.Equals(text4, "false", StringComparison.OrdinalIgnoreCase))
			{
				return string.Empty;
			}
		}
		if (readOnlyMode)
		{
			string text5 = siteMapNode["showInReadOnlyMode"];
			if (string.IsNullOrEmpty(text5))
			{
				return string.Empty;
			}
			if (!text5.Equals("true", StringComparison.OrdinalIgnoreCase))
			{
				return string.Empty;
			}
		}
		string title = siteMapNode.Title;
		title = ResolveResource(title);
		string description = siteMapNode.Description;
		description = ResolveResource(description);
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(htmlPrefixMarkup);
		stringBuilder.Append("<a class='static menu-item' href='");
		string url = siteMapNode.Url;
		if (url != null)
		{
			url = url.Trim();
			if (useDescription)
			{
				url = HttpEncodingUtility.UrlPathEncode(url);
				if (applicationId != Guid.Empty)
				{
					int num = url.IndexOf("?");
					url = ((num <= -1) ? (url + "?") : (url + "&"));
					url += SPHttpUtility.UrlKeyValueEncode("appid", applicationId.ToString());
				}
				stringBuilder.Append(url);
			}
			else
			{
				stringBuilder.Append(url);
			}
		}
		stringBuilder.Append("' title='");
		stringBuilder.Append(HttpEncodingUtility.HtmlAttributeEncode(useDescription ? description : siteMapNode.Url));
		stringBuilder.Append("' ");
		stringBuilder.Append("id='");
		stringBuilder.Append(HttpEncodingUtility.HtmlAttributeEncode(siteMapNode["Id"]));
		stringBuilder.Append("'>");
		stringBuilder.Append(SPHttpUtility.HtmlEncode(title));
		stringBuilder.Append("</a>");
		return stringBuilder.ToString();
	}

	internal static bool AreEquivalent(string thisString, string thatString, StringComparison comparison)
	{
		if (string.IsNullOrEmpty(thisString) && string.IsNullOrEmpty(thatString))
		{
			return true;
		}
		return string.Equals(thisString, thatString, comparison);
	}

	internal static SPDatabase GetHelpSearchDatabase(SPSearchServiceInstance spSearchServiceInstance)
	{
		return spSearchServiceInstance.SearchDatabase;
	}

	internal static void SetHelpSearchDatabase(SPSearchServiceInstance spSearchServiceInstance, object value)
	{
		spSearchServiceInstance.SearchDatabase = (SPSearchDatabase)value;
	}

	internal static string ValidateWssDatabase(string serverName, string wssDBConnectionString)
	{
		string text = null;
		try
		{
			SPServer sPServer = SPFarm.Local.Servers[serverName];
			SPSearchServiceInstance value = sPServer.ServiceInstances.GetValue<SPSearchServiceInstance>();
			SPDatabase helpSearchDatabase = GetHelpSearchDatabase(value);
			if (helpSearchDatabase == null)
			{
				text = SspUtility.ValidateNewDatabase(wssDBConnectionString);
			}
			else
			{
				SqlConnectionStringBuilder sqlConnectionStringBuilder = new SqlConnectionStringBuilder(wssDBConnectionString);
				if (!AreEquivalent(helpSearchDatabase.Username, sqlConnectionStringBuilder.UserID, StringComparison.OrdinalIgnoreCase) || !AreEquivalent(helpSearchDatabase.Password, sqlConnectionStringBuilder.Password, StringComparison.Ordinal))
				{
					SqlSession sqlSession = new SqlSession(wssDBConnectionString);
					try
					{
						sqlSession.TestConnection();
					}
					catch (Exception ex)
					{
						text = ex.Message;
						ULS.SendTraceTag(1684890417u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "TestConnection() throws an exception: {0}", text);
					}
				}
			}
		}
		catch (Exception ex2)
		{
			text = ex2.Message;
			ULS.SendTraceTag(1684890418u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "TestConnection() throws an exception: {0}", text);
		}
		return text;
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

	internal static string GetPassword(RegistryKey secretsKey, string accountName, string desc, string secret)
	{
		ULS.SendTraceTag(1684890422u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Warning: About to get password for account '{0}' from '{1}' ('{2}'). Description: {3}.", accountName, secretsKey.ToString(), secret, desc);
		object value = secretsKey.GetValue(secret, null);
		if (value == null)
		{
			ULS.SendTraceTag(1684890423u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Warning: Could not find secret blob for account '{0}' from '{1}' ('{2}'). Description: {3}.", accountName, secretsKey.ToString(), secret, desc);
		}
		else
		{
			if (accountName != null && accountName.Trim().Length > 0)
			{
				string strPassword = null;
				Microsoft.Office.Server.Search.Administration.UnsafeNativeMethods.UnencryptKey((byte[])value, desc, ref strPassword);
				return strPassword;
			}
			ULS.SendTraceTag(1684890424u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Warning: Skipping secret extraction because account '{0}' from '{1}' ('{2}') is empty. Description: {3}.", accountName, secretsKey.ToString(), secret, desc);
		}
		return string.Empty;
	}

	internal static bool SetPassword(string secretsKeyName, string accountName, SecureString password, string desc, string secret)
	{
		ULS.SendTraceTag(1684890425u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Warning: About to set password for account '{0}' from '{1}' ('{2}'). Description: {3}.", accountName, secretsKeyName, secret, desc);
		Microsoft.Office.Server.Search.Administration.UnsafeNativeMethods.EncryptKey(password, desc, out var cipherText);
		if (cipherText == null)
		{
			ULS.SendTraceTag(1684890672u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "Warning: Could not encrypt the password for account '{0}' in '{1}' ('{2}'). Description: {3}.", accountName, secretsKeyName, secret, desc);
			return false;
		}
		using (RegistryKey registryKey = Registry.LocalMachine.OpenSubKey(secretsKeyName, RegistryKeyPermissionCheck.ReadWriteSubTree))
		{
			if (registryKey == null)
			{
				return false;
			}
			registryKey.SetValue(secret, cipherText, RegistryValueKind.Binary);
		}
		return true;
	}

	private static SqlSession GetSqlSession(SearchServiceApplication application)
	{
		return application.SearchAdminDatabase.SqlSession;
	}

	private static SqlSession GetSearchSettingsSqlSession(SearchServiceApplication application)
	{
		return application.SearchSettingsStoreSqlSession;
	}

	internal static void AddProperty<T>(SearchServiceApplication application, string name, T newValue)
	{
		bool gotProperty;
		T propertyEx = GetPropertyEx<T>(GetSqlSession(application), name, out gotProperty);
		if (!gotProperty || !propertyEx.Equals(newValue))
		{
			AddPropertyEx(application, name, newValue);
		}
	}

	private static void AddPropertyEx(SearchServiceApplication application, string name, object value)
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

	internal static void DeleteProperties(SearchServiceApplication application, string pattern, List<string> propertiesToKeep)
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

	internal static void DeleteProperty(SearchServiceApplication application, string name)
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

	internal static void AddStringProperty(SearchServiceApplication application, string name, string newValue)
	{
		newValue = ((newValue != null) ? newValue.Trim() : string.Empty);
		bool gotProperty;
		string propertyEx = GetPropertyEx<string>(GetSqlSession(application), name, out gotProperty);
		if (!gotProperty || !newValue.Equals(propertyEx, StringComparison.OrdinalIgnoreCase))
		{
			AddPropertyEx(application, name, newValue);
		}
	}

	internal static string GetStringProperty(SearchServiceApplication application, string name)
	{
		return GetProperty(GetSqlSession(application), name, string.Empty);
	}

	internal static string GetStringProperty(SqlSession sqlSession, string name)
	{
		return GetProperty(sqlSession, name, string.Empty);
	}

	internal static string GetStringProperty(SearchServiceApplication application, string name, string defaultValue)
	{
		return GetProperty(GetSqlSession(application), name, defaultValue);
	}

	internal static bool TryGetStringProperty(SearchServiceApplication application, string name, ref string strVal)
	{
		bool gotProperty;
		string propertyEx = GetPropertyEx<string>(GetSqlSession(application), name, out gotProperty);
		if (gotProperty)
		{
			strVal = propertyEx;
		}
		return gotProperty;
	}

	internal static bool TryGetGuidProperty(SearchServiceApplication application, string name, ref Guid guidVal)
	{
		guidVal = GetPropertyEx<Guid>(GetSqlSession(application), name, out var gotProperty);
		return gotProperty;
	}

	internal static void SetStringProperty(SearchServiceApplication application, string name, string newValue)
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

	internal static void SetGuidProperty(SearchServiceApplication application, string name, Guid newValue)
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

	internal static void AddDateTimeProperty(SearchServiceApplication application, string name, DateTime newValue)
	{
		AddProperty(application, name, newValue);
	}

	internal static DateTime GetDateTimeProperty(SearchServiceApplication application, string name, DateTime defaultValue)
	{
		return GetProperty(GetSqlSession(application), name, defaultValue);
	}

	internal static bool TryGetDateTimeProperty(SearchServiceApplication application, string name, ref DateTime dateVal)
	{
		bool gotProperty;
		DateTime propertyEx = GetPropertyEx<DateTime>(GetSqlSession(application), name, out gotProperty);
		if (gotProperty)
		{
			dateVal = propertyEx;
		}
		return gotProperty;
	}

	internal static void SetDateTimeProperty(SearchServiceApplication application, string name, DateTime newValue)
	{
		SetProperty(GetSqlSession(application), name, newValue);
	}

	internal static void AddIntegerProperty(SearchServiceApplication application, string name, int newValue)
	{
		AddProperty(application, name, newValue);
	}

	internal static int GetIntegerProperty(SearchServiceApplication application, string name, int defaultValue)
	{
		return GetProperty(GetSqlSession(application), name, defaultValue);
	}

	internal static bool TryGetIntegerProperty(SearchServiceApplication application, string name, ref int intVal)
	{
		bool gotProperty;
		int propertyEx = GetPropertyEx<int>(GetSqlSession(application), name, out gotProperty);
		if (gotProperty)
		{
			intVal = propertyEx;
		}
		return gotProperty;
	}

	internal static void SetIntegerProperty(SearchServiceApplication application, string name, int newValue)
	{
		SetProperty(GetSqlSession(application), name, newValue);
	}

	internal static float GetFloatProperty(SearchServiceApplication application, string name, float defaultValue)
	{
		return GetPropertyEx(GetSqlSession(application), name, defaultValue, checkReturnType: false);
	}

	internal static bool TryGetFloatProperty(SearchServiceApplication application, string name, ref float floatVal)
	{
		bool gotProperty;
		float propertyEx = GetPropertyEx<float>(GetSqlSession(application), name, out gotProperty);
		if (gotProperty)
		{
			floatVal = propertyEx;
		}
		return gotProperty;
	}

	internal static void SetFloatProperty(SearchServiceApplication application, string name, float newValue)
	{
		SetProperty(GetSqlSession(application), name, newValue);
	}

	internal static bool GetBoolProperty(SearchServiceApplication application, string name)
	{
		return GetBoolProperty(application, name, defaultValue: false);
	}

	internal static bool GetBoolProperty(SearchServiceApplication application, string name, bool defaultValue)
	{
		return GetProperty(GetSqlSession(application), name, defaultValue);
	}

	internal static bool TryGetBoolProperty(SearchServiceApplication application, string name, ref bool boolVal)
	{
		bool gotProperty;
		bool propertyEx = GetPropertyEx<bool>(GetSqlSession(application), name, out gotProperty);
		if (gotProperty)
		{
			boolVal = propertyEx;
		}
		return gotProperty;
	}

	internal static void SetBoolProperty(SearchServiceApplication application, string name, bool newValue)
	{
		SetProperty(GetSqlSession(application), name, newValue);
	}

	internal static void TryGetBoolPropertyList(SearchServiceApplication application, string name, ref List<bool> boolList)
	{
		List<bool> propertyList = GetPropertyList<bool>(application, name);
		if (propertyList.Count != 0)
		{
			boolList = propertyList;
		}
	}

	internal static void AddByteProperty(SearchServiceApplication application, string name, byte newValue)
	{
		AddProperty(application, name, newValue);
	}

	internal static byte GetByteProperty(SearchServiceApplication application, string name, out bool gotProperty)
	{
		return GetPropertyEx<byte>(GetSqlSession(application), name, out gotProperty);
	}

	internal static bool TryGetByteProperty(SearchServiceApplication application, string name, ref byte byteVal)
	{
		bool gotProperty;
		byte propertyEx = GetPropertyEx<byte>(GetSqlSession(application), name, out gotProperty);
		if (gotProperty)
		{
			byteVal = propertyEx;
		}
		return gotProperty;
	}

	internal static void SetPropertyList<T>(SearchServiceApplication application, string name, List<T> propertyList)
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

	internal static void SetPropertyArray<T>(SearchServiceApplication application, string name, T[] propertyArray)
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

	internal static List<T> GetPropertyList<T>(SearchServiceApplication application, string name)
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

	internal static void TryGetStringPropertyList(SearchServiceApplication application, string name, ref List<string> strList)
	{
		List<string> propertyList = GetPropertyList<string>(application, name);
		if (propertyList.Count != 0)
		{
			strList = propertyList;
		}
	}

	internal static void TryGetIntegerPropertyList(SearchServiceApplication application, string name, ref List<int> intList)
	{
		List<int> propertyList = GetPropertyList<int>(application, name);
		if (propertyList.Count != 0)
		{
			intList = propertyList;
		}
	}

	internal static void TryGetBytePropertyList(SearchServiceApplication application, string name, ref List<byte> byteList)
	{
		List<byte> propertyList = GetPropertyList<byte>(application, name);
		if (propertyList.Count != 0)
		{
			byteList = propertyList;
		}
	}

	internal static void TryGetGuidPropertyList(SearchServiceApplication application, string name, ref List<Guid> guidList)
	{
		List<Guid> propertyList = GetPropertyList<Guid>(application, name);
		if (propertyList.Count != 0)
		{
			guidList = propertyList;
		}
	}

	internal static bool TryGetDictionaryProperty<TKey, TValue>(SearchServiceApplication application, string name, ref Dictionary<TKey, TValue> dictionaryVal)
	{
		bool gotProperty;
		string propertyEx = GetPropertyEx<string>(GetSqlSession(application), name, out gotProperty);
		if (gotProperty)
		{
			dictionaryVal = Microsoft.Office.Server.Search.Administration.SerializationHelper.Deserialize<Dictionary<TKey, TValue>>(propertyEx);
		}
		return gotProperty;
	}

	internal static void SetDictionaryProperty<TKey, TValue>(SearchServiceApplication application, string name, Dictionary<TKey, TValue> newValue)
	{
		string value = Microsoft.Office.Server.Search.Administration.SerializationHelper.Serialize(newValue);
		SetProperty(GetSqlSession(application), name, value);
	}

	internal static void TryGetSPEncryptedStringProperty(SearchServiceApplication application, string name, ref SPEncryptedString encryptedString)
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
			throw new InvalidOperationException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.SearchServiceInstanceProvisioning_InstanceProvisioningFailed, CultureInfo.CurrentCulture), new object[1] { serviceInstance.Server.Name }));
		}
	}

	internal static void SetStringSchemaParameter(SearchServiceApplication application, string name, string value)
	{
		SetSchemaParameter(application, name, value);
	}

	internal static string GetStringSchemaParameter(SearchServiceApplication application, string name, string defaultValue)
	{
		return (string)GetSchemaParameter(application, name, defaultValue);
	}

	internal static void SetBoolSchemaParameter(SearchServiceApplication application, string name, bool value)
	{
		SetSchemaParameter(application, name, Convert.ToSingle(value, CultureInfo.InvariantCulture));
	}

	internal static bool GetBoolSchemaParameter(SearchServiceApplication application, string name, bool defaultValue)
	{
		return Convert.ToBoolean(GetSchemaParameter(application, name, defaultValue), CultureInfo.InvariantCulture);
	}

	internal static void SetFloatSchemaParameter(SearchServiceApplication application, string name, float value)
	{
		SetSchemaParameter(application, name, value);
	}

	internal static float GetFloatSchemaParameter(SearchServiceApplication application, string name, float defaultValue)
	{
		return (float)GetSchemaParameter(application, name, defaultValue);
	}

	internal static void SetIntegerSchemaParameter(SearchServiceApplication application, string name, int value)
	{
		SetSchemaParameter(application, name, (float)value);
	}

	internal static int GetIntegerSchemaParameter(SearchServiceApplication application, string name, int defaultValue)
	{
		return (int)GetSchemaParameter(application, name, defaultValue);
	}

	private static void SetSchemaParameter(SearchServiceApplication application, string name, object value)
	{
		if (application == null)
		{
			throw new ArgumentNullException("application");
		}
		if (name == null || name.Trim().Length == 0)
		{
			throw new ArgumentNullException("name");
		}
		if (value == null)
		{
			throw new ArgumentNullException("value");
		}
		bool flag = false;
		string value2 = string.Empty;
		float num = 0f;
		name = name.Trim();
		if (typeof(string) == value.GetType())
		{
			flag = true;
			value2 = (string)value;
		}
		else
		{
			if (!(typeof(float) == value.GetType()))
			{
				throw new ArgumentException(string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchSetting_InvalidSchemaType), new object[3]
				{
					value.GetType().ToString(),
					value.ToString(),
					name
				}));
			}
			num = (float)value;
		}
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_SetSchemaParameter");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ParamName", SqlDbType.NVarChar).Value = name;
		sqlCommand.Parameters.Add("@IsString", SqlDbType.Bit).Value = flag;
		sqlCommand.Parameters.Add("@strValue", SqlDbType.NVarChar).Value = value2;
		sqlCommand.Parameters.Add("fltValue", SqlDbType.Float).Value = num;
		GetSearchSettingsSqlSession(application).ExecuteNonQuery(sqlCommand);
	}

	private static object GetSchemaParameter(SearchServiceApplication application, string name, object defaultValue)
	{
		if (application == null)
		{
			throw new ArgumentNullException("application");
		}
		if (name == null || name.Trim().Length == 0)
		{
			throw new ArgumentNullException("name");
		}
		object obj = null;
		name = name.Trim();
		using (SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetSchemaParameter"))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@ParamName", SqlDbType.NVarChar).Value = name;
			sqlCommand.Parameters["@ParamName"].Direction = ParameterDirection.Input;
			sqlCommand.Parameters.Add("@IsString", SqlDbType.Bit).Direction = ParameterDirection.Output;
			sqlCommand.Parameters.Add("@strValue", SqlDbType.NVarChar, 256).Direction = ParameterDirection.Output;
			sqlCommand.Parameters.Add("@fltValue", SqlDbType.Float).Direction = ParameterDirection.Output;
			GetSearchSettingsSqlSession(application).ExecuteNonQuery(sqlCommand);
			object value = sqlCommand.Parameters["@IsString"].Value;
			if (value != null && !Convert.IsDBNull(value))
			{
				obj = ((!(bool)value) ? ((object)(float)(double)sqlCommand.Parameters["@fltValue"].Value) : ((string)sqlCommand.Parameters["@strValue"].Value));
			}
		}
		if (obj == null || Convert.IsDBNull(obj))
		{
			return defaultValue;
		}
		return obj;
	}

	internal static string AppendQueryStringParameterToUrl(string strUrl, string key, string value)
	{
		strUrl = ((strUrl.IndexOf('?') != -1) ? (strUrl + "&") : (strUrl + "?"));
		strUrl = strUrl + SPHttpUtility.UrlKeyValueEncode(key) + "=" + SPHttpUtility.UrlKeyValueEncode(value);
		return strUrl;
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
			text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_Kilobyte_Label);
		}
		else if (num == 1)
		{
			text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_Megabyte_Label);
		}
		else if (num == 2)
		{
			text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_Gigabyte_Label);
		}
		else if (num >= 3)
		{
			text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_Terabyte_Label);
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

	internal static string GetDiskSpaceString(SearchServiceInstance serviceInstance, SearchServiceApplication searchApp)
	{
		_ = serviceInstance.Server.Name;
		Hashtable hashtable = new Hashtable();
		string empty = string.Empty;
		StringBuilder stringBuilder = new StringBuilder();
		if (hashtable.Keys.Count == 0 && !string.IsNullOrEmpty(empty))
		{
			stringBuilder.Append(SPHttpUtility.HtmlEncode(empty));
			return stringBuilder.ToString();
		}
		string text = null;
		int num = 0;
		foreach (string key in hashtable.Keys)
		{
			if (num > 0)
			{
				stringBuilder.Append("; ");
			}
			stringBuilder.Append("<span dir=\"ltr\">");
			stringBuilder.Append(SPHttpUtility.HtmlEncode(key));
			stringBuilder.Append(" ");
			stringBuilder.Append("</span>");
			stringBuilder.Append("<span dir=\"ltr\">");
			text = hashtable[key].ToString();
			stringBuilder.Append(SPHttpUtility.HtmlEncode(text));
			stringBuilder.Append("</span>");
			num++;
		}
		return stringBuilder.ToString();
	}

	internal static byte[] GetJoinDataAsBlob(List<int> joinData, int maxRows)
	{
		new StringBuilder();
		int count = joinData.Count;
		int num = ((maxRows == 0) ? count : Math.Min(count, maxRows));
		byte[] array = new byte[num * 4];
		for (int i = 0; i < num; i++)
		{
			int num2 = joinData[i];
			array[i * 4] = (byte)(num2 >> 24);
			array[i * 4 + 1] = (byte)(num2 >> 16);
			array[i * 4 + 2] = (byte)(num2 >> 8);
			array[i * 4 + 3] = (byte)num2;
		}
		return array;
	}

	internal static string GetSanitizedStringForSql(string original)
	{
		return original.Replace("'", "''");
	}

	internal static string GetDatabaseName(CrawlStore crawlstore)
	{
		SearchGathererDatabase database = crawlstore.Database;
		return database.Server.Name + "\\" + database.Name;
	}

	internal static void InitContentSourceCollections(SearchServiceApplication searchapp, List<int> contentSourcesIds, SortedList<int, string> contentSourcesSortedById)
	{
		if (contentSourcesIds == null || contentSourcesSortedById == null || searchapp == null)
		{
			return;
		}
		Content content = new Content(searchapp);
		if (content.ContentSources.Count < 1)
		{
			return;
		}
		foreach (ContentSource contentSource in content.ContentSources)
		{
			contentSourcesIds.Add(contentSource.Id);
			contentSourcesSortedById.Add(contentSource.Id, contentSource.Name);
		}
	}

	internal static void ThrowIfConnectorSearchApplication(IInternalSearchServiceApplication searchApp)
	{
	}

	internal static string GetLocCrawlStatus(CrawlStatus status, SearchServiceApplication searchApp)
	{
		string[] array = new string[14]
		{
			Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ContentSource_StatusIdle_Text),
			Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ContentSource_StatusFullCrawl_Text),
			Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ContentSource_StatusPaused_Text),
			string.Empty,
			Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ContentSource_StatusRecovering_Text),
			Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ContentSource_StatusShutdown_Text),
			Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ContentSource_StatusIncCrawl_Text),
			Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ContentSource_StatusNotifications_Text),
			Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ContentSource_StatusCrawlStopping_Text),
			Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ContentSource_StatusPausing_Text),
			string.Empty,
			Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ContentSource_StatusResuming_Text),
			Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ContentSource_StatusStarting_Text),
			Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ContentSource_StatusCompleting_Text)
		};
		if (searchApp.IsPaused() > 0)
		{
			return Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdminWebPart_PausedBySystem);
		}
		if (status < CrawlStatus.Idle || (int)status >= array.Length)
		{
			throw new ArgumentOutOfRangeException("status", (int)status, "CrawlStatus and CrawlStatusDescriptions are out of sync");
		}
		return array[(int)status];
	}

	internal static string GetLocCrawlType(int crawlType)
	{
		return (CrawlType)crawlType switch
		{
			CrawlType.Full => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_FullCrawl), 
			CrawlType.Incremental => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_IncrementalCrawl), 
			CrawlType.Delete => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_DeleteCrawl), 
			CrawlType.Continuous => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.S2AdminWebPart_ContinuousCrawl), 
			_ => throw new ArgumentOutOfRangeException("crawlType", crawlType, "CrawlType and CrawlTypeDescriptions are out of sync"), 
		};
	}

	internal static string GetLocContinuousCrawlStatus(ContinuousCrawlStatus status, SearchServiceApplication searchApp)
	{
		if (searchApp.IsPaused() > 0)
		{
			return Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdminWebPart_PausedBySystem);
		}
		string[] array = new string[3]
		{
			string.Empty,
			Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ContentSource_CrawlingContinuous_Text),
			Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ContentSource_DisablingContinuous_Text)
		};
		if (status < ContinuousCrawlStatus.Idle || (int)status >= array.Length)
		{
			throw new ArgumentOutOfRangeException("status", (int)status, "ContinuousCrawlStatus and Descriptions are out of sync");
		}
		return array[(int)status];
	}

	internal static HealthCheckState GetSearchCrawlState(CrawlComponentState crawlComponentState)
	{
		switch (crawlComponentState)
		{
		case CrawlComponentState.Ready:
			return HealthCheckState.Active;
		case CrawlComponentState.Disabled:
		case CrawlComponentState.DisableForRemove:
			return HealthCheckState.Failed;
		default:
			return HealthCheckState.Degraded;
		}
	}

	internal static string GetLocContentSourceStatus(ContentSource cs, SearchServiceApplication searchApp)
	{
		if (cs.ContinuousCrawlStatus != ContinuousCrawlStatus.Idle)
		{
			return GetLocContinuousCrawlStatus(cs.ContinuousCrawlStatus, searchApp);
		}
		return GetLocCrawlStatus(cs.CrawlStatus, searchApp);
	}

	internal static string FormatTimeSpan(TimeSpan ts)
	{
		if (ts.Days != 0)
		{
			return string.Format(CultureInfo.CurrentUICulture, "{0:D}:{1:D2}:{2:D2}", new object[3]
			{
				ts.Days * 24 + ts.Hours,
				ts.Minutes,
				ts.Seconds
			});
		}
		return string.Format(CultureInfo.CurrentUICulture, "{0:D2}:{1:D2}:{2:D2}", new object[3] { ts.Hours, ts.Minutes, ts.Seconds });
	}

	internal static string FormatDateTime(DateTime dateTime)
	{
		return dateTime.ToString("g", CultureInfo.CurrentUICulture);
	}

	internal static string CleanupDatabaseName(string name)
	{
		StringBuilder stringBuilder = new StringBuilder();
		foreach (char c in name)
		{
			if (char.IsLetterOrDigit(c))
			{
				stringBuilder.Append(c);
			}
			else
			{
				stringBuilder.Append('_');
			}
		}
		return stringBuilder.ToString();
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

	internal static void CompleteSearchServiceInstanceProvisioning(ICollection<SearchServiceInstance> instances, UpdateProgressDelegate UpdateProgress)
	{
		int count = instances.Count;
		int num = 0;
		DateTime now = DateTime.Now;
		while (num != count)
		{
			num = 0;
			foreach (SearchServiceInstance instance in instances)
			{
				SearchServiceInstance searchServiceInstance = instance.Clone() as SearchServiceInstance;
				if (searchServiceInstance == null)
				{
					string message = string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.SearchServiceInstanceProvisioning_SearchServiceInstanceDeleted, CultureInfo.CurrentCulture), new object[1] { instance.Server.Name });
					throw new InvalidOperationException(message);
				}
				if (searchServiceInstance.Status == SPObjectStatus.Online)
				{
					num++;
				}
				else if (searchServiceInstance.Status != SPObjectStatus.Provisioning)
				{
					string message2 = string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.SearchServiceInstanceProvisioning_InstanceProvisioningFailed, CultureInfo.CurrentCulture), new object[1] { instance.Server.Name });
					throw new InvalidOperationException(message2);
				}
			}
			double totalSeconds = (DateTime.Now - now).TotalSeconds;
			if (totalSeconds > 300.0)
			{
				string stringWithCultureInfo = Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.SearchServiceInstanceProvisioning_InstancesProvisioningTimeout, CultureInfo.CurrentCulture);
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
				string message = string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.NoServer, CultureInfo.CurrentCulture), new object[1] { server });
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
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetStringWithCultureInfo(Microsoft.Office.Server.Search.LocStringId.SPSearch_SearchServiceProvisioningTimerJobDisabledErrorText, CultureInfo.CurrentCulture));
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
		SearchServiceInstance serviceInstanceOnServer = GetServiceInstanceOnServer<SearchServiceInstance>(serverName);
		StartServiceInstance(serviceInstanceOnServer, force);
	}

	internal static SPException ConvertToSPException(Exception ex, SPServer indexServer)
	{
		return ConvertToSPException(ex, indexServer, null);
	}

	internal static SPException ConvertToSPException(Exception ex, SearchServiceApplication srvApplication)
	{
		if (srvApplication == null || srvApplication.AdminComponent == null || srvApplication.AdminComponent.Server == null)
		{
			return null;
		}
		return ConvertToSPException(ex, srvApplication.AdminComponent.Server.Server, srvApplication);
	}

	internal static SPException ConvertToSPException(Exception ex, SPServer server, SearchServiceApplication srvApplication)
	{
		if (ex == null)
		{
			throw new ArgumentNullException("ex");
		}
		if (server == null)
		{
			return null;
		}
		try
		{
			Exception ex2 = ex;
			while (ex.InnerException != null)
			{
				ex = ex.InnerException;
			}
			if (ex is SocketException { SocketErrorCode: var socketErrorCode })
			{
				switch (socketErrorCode)
				{
				case SocketError.TimedOut:
					return new SPException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchSettings_IndexerProxyConnection_Error), new object[1] { server.Name }));
				case SocketError.ConnectionRefused:
					return new SPException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchSettings_IISStopped_Error), new object[1] { server.Name }));
				}
			}
			WebException ex4 = ex2 as WebException;
			if (srvApplication != null && ex4 != null)
			{
				if (ex4.Response is HttpWebResponse httpWebResponse)
				{
					if (httpWebResponse.StatusCode == HttpStatusCode.ServiceUnavailable)
					{
						return new SPException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchSettings_ApplicationWS_Error), new object[2] { server.Name, srvApplication.Name }));
					}
					if (httpWebResponse.StatusCode == HttpStatusCode.NotFound)
					{
						return new SPException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchSettings_IisVdir_Error), new object[2] { server.Name, srvApplication.Name }));
					}
				}
				return new SPException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchSettings_AppIndexerConnection_Error), new object[2] { server.Name, srvApplication.Name }));
			}
			if (ex is COMException ex5)
			{
				if (ex5.ErrorCode == -2147023827)
				{
					return new SPException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchSettings_ServiceStartLogon_Error), new object[1] { server.Name }));
				}
				if (srvApplication != null && ex5.ErrorCode == -2147024875)
				{
					return new SPException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchSettings_GathererCorrupt_Error), new object[2] { server.Name, srvApplication.Name }));
				}
			}
			if (ex is FaultException<ExceptionDetail> ex6)
			{
				string text = ex6.Message.ToLower(CultureInfo.InvariantCulture);
				if (text.Contains("8007042d"))
				{
					return new SPException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchSettings_ServiceStartLogon_Error), new object[1] { server.Name }));
				}
				if (srvApplication != null && text.Contains("80070015"))
				{
					return new SPException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchSettings_GathererCorrupt_Error), new object[2] { server.Name, srvApplication.Name }));
				}
				if (ex6.Detail.InnerException.Type == "System.Collections.Generic.KeyNotFoundException")
				{
					return CheckTimerJobStatus((srvApplication == null) ? null : srvApplication.Name, server.Name, server.Role == SPServerRole.SingleServer);
				}
			}
			if (ex is KeyNotFoundException)
			{
				return CheckTimerJobStatus((srvApplication == null) ? null : srvApplication.Name, server.Name, server.Role == SPServerRole.SingleServer);
			}
		}
		catch (Exception ex7)
		{
			ULS.SendTraceTag(1684891186u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "ConvertToSPException failed with exception: '%s'. Ignored.", ex7.ToString());
		}
		return null;
	}

	private static SPException CheckTimerJobStatus(string ssaName, string ServerName, bool isBasicInstallation)
	{
		if (string.IsNullOrEmpty(ssaName))
		{
			return new SPException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchSettings_GathererMount_Error), new object[1] { ServerName }));
		}
		TimeSpan timeSpan = default(TimeSpan);
		SPFarm local = SPFarm.Local;
		SPJobDefinition sPJobDefinition = (isBasicInstallation ? ((SPJobDefinition)ApplicationServerJob.GetInstance(local)) : ((SPJobDefinition)ApplicationServerAdministrationServiceJob.GetInstance(local)));
		if (sPJobDefinition == null)
		{
			string format = (isBasicInstallation ? Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchSettings_JobDoesntExistBasic_Error) : Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchSettings_JobDoesntExistFarm_Error));
			return new SPException(string.Format(CultureInfo.InvariantCulture, format, new object[2] { ServerName, ssaName }));
		}
		timeSpan = TimeSpan.MinValue;
		bool flag = sPJobDefinition.LastRunTime == DateTime.MinValue;
		if (!flag)
		{
			SPService service = sPJobDefinition.Service;
			if (service != null)
			{
				try
				{
					SPRunningJob instance = service.RunningJobs.GetInstance(sPJobDefinition.Id, ServerName);
					timeSpan = DateTime.Now - instance.StartTime;
				}
				catch (ArgumentOutOfRangeException)
				{
				}
			}
		}
		if (flag || sPJobDefinition.IsDisabled || timeSpan.TotalSeconds > 120.0)
		{
			string format2 = (isBasicInstallation ? Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchSettings_JobDisabledBasic_Error) : Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchSettings_JobDisabledFarm_Error));
			return new SPException(string.Format(CultureInfo.InvariantCulture, format2, new object[2] { ServerName, ssaName }));
		}
		return new SPException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchSettings_GathererNotProvisioned_Error), new object[2] { ServerName, ssaName }));
	}

	internal static void ValidatePremiumSKU()
	{
		if (!IsMOSSEnterpriseSKU())
		{
			throw new LicensingException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.FAST_ENTERPRISE_NOT_ENABLED));
		}
	}

	internal static bool IsMOSSEnterpriseSKU()
	{
		if (SetupLicensing.IsProductInstalled(SetupLicensingConstants.Acid.OfficeServerPremiumTrial, SetupLicensingConstants.Acid.OfficeServerPremium))
		{
			return true;
		}
		return false;
	}

	internal static bool IsSharePointServerFISEnterpriseSKU()
	{
		if (SetupLicensing.IsProductInstalled(SetupLicensingConstants.Acid.OfficeServerFisEnterpriseTrial, SetupLicensingConstants.Acid.OfficeServerFisEnterprise))
		{
			return true;
		}
		return false;
	}

	internal static bool IsSPFSKU()
	{
		if (object.Equals(SetupLicensing.DominantInstalledProduct, SetupLicensingConstants.Acid.Wss))
		{
			return true;
		}
		return false;
	}

	internal static bool CanUseSocialFeatures(SPContext context)
	{
		bool result = true;
		if (context != null && context.Site != null && !context.Site.WebApplication.IsUserLicensedForEntity("MySites"))
		{
			result = false;
		}
		return result;
	}

	internal static void ValidateRestoreTypeForSPFSKU(SPRestoreMethodType restoreMethodType)
	{
		if (IsSPFSKU() && restoreMethodType != SPRestoreMethodType.Overwrite)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.BackupRestore_NotSupportedRestoreTypeForSPF_ErrorLog));
		}
	}

	internal static bool IsMSSSKU()
	{
		return false;
	}

	internal static bool IsMSSExpressSKU()
	{
		return false;
	}

	internal static bool IsMOSSSKU()
	{
		if (!IsMSSSKU() && !IsMSSExpressSKU() && !IsSPFSKU())
		{
			return true;
		}
		return false;
	}

	internal static bool IsMOSSSKUStandalone()
	{
		if (IsMOSSSKU())
		{
			return SPServer.LocalServerRole == SPServerRole.SingleServer;
		}
		return false;
	}

	internal static bool IsStandalone()
	{
		return SPServer.LocalServerRole == SPServerRole.SingleServer;
	}

	internal static string GetCentralAdminHelpTopic(string Topic)
	{
		if (IsMSSExpressSKU() || IsMSSSKU())
		{
			return "MSSCentralAdmin_" + Topic;
		}
		return "WSSCentralAdmin_" + Topic;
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

	internal static Dictionary<Microsoft.Office.Server.Search.NGenWrapper<Guid>, string> GetDBVersion(SearchDatabase db)
	{
		Dictionary<Microsoft.Office.Server.Search.NGenWrapper<Guid>, string> dictionary = new Dictionary<Microsoft.Office.Server.Search.NGenWrapper<Guid>, string>();
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_UpdateCrawlStoreID");
		sqlCommand.CommandText = "SELECT VersionId, Version FROM dbo.Versions";
		using SqlDataReader sqlDataReader = db.SqlSession.ExecuteReader(sqlCommand);
		while (sqlDataReader.Read())
		{
			Guid guid = (Guid)sqlDataReader["VersionId"];
			string value = (string)sqlDataReader["Version"];
			if (guid != Guid.Empty)
			{
				dictionary.Add(guid, value);
			}
		}
		return dictionary;
	}

	internal static void ValidateDatabaseMove(SearchServiceApplication searchApp, SearchDatabase oldDB, SearchDatabase newDB)
	{
		if (searchApp.IsPaused() == 0)
		{
			string message = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DatabaseMoveApplicationIsNotPaused);
			throw new InvalidOperationException(message);
		}
		Dictionary<Microsoft.Office.Server.Search.NGenWrapper<Guid>, string> dBVersion = GetDBVersion(oldDB);
		Dictionary<Microsoft.Office.Server.Search.NGenWrapper<Guid>, string> dBVersion2 = GetDBVersion(newDB);
		bool flag = true;
		if (dBVersion.Count != dBVersion2.Count)
		{
			flag = false;
		}
		else
		{
			foreach (KeyValuePair<Microsoft.Office.Server.Search.NGenWrapper<Guid>, string> item in dBVersion)
			{
				if (!dBVersion2.TryGetValue(item.Key, out var value) || value != item.Value)
				{
					flag = false;
					break;
				}
			}
		}
		if (!flag)
		{
			string message2 = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.DatabaseMoveVersionsDoNotMatch);
			throw new InvalidOperationException(message2);
		}
	}

	internal static IEnumerable<SearchServiceInstance> GetServiceInstancesForApplication(SearchServiceApplication searchApp)
	{
		Dictionary<Guid, SearchServiceInstance> dictionary = new Dictionary<Guid, SearchServiceInstance>();
		SearchServiceInstance server = searchApp.AdminComponent.Server;
		if (server != null && !dictionary.ContainsKey(server.Id))
		{
			dictionary.Add(server.Id, server);
		}
		foreach (CrawlComponent item in (IEnumerable<CrawlComponent>)searchApp.CrawlComponents)
		{
			SearchServiceInstance server2 = item.Server;
			if (server2 != null && !dictionary.ContainsKey(server2.Id))
			{
				dictionary.Add(server2.Id, server2);
			}
		}
		return dictionary.Values;
	}

	internal static void ReprovisionServiceAfterDBMove(SearchServiceApplication searchApp)
	{
		foreach (SearchServiceInstance item in GetServiceInstancesForApplication(searchApp))
		{
			ULS.SendTraceTag(1702312051u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "ReprovisionServiceAfterDBMove: Creating timer job to restart Search Service on {0}.", item.Server.Name);
			SPServiceInstanceJobDefinition sPServiceInstanceJobDefinition = new SPServiceInstanceJobDefinition(item, provision: true);
			sPServiceInstanceJobDefinition.Schedule = new SPOneTimeSchedule(DateTime.Now + new TimeSpan(0, 1, 30));
			sPServiceInstanceJobDefinition.Update(ensure: true);
		}
	}

	internal static string GetQueryLanguageDisplayName(int lcid)
	{
		return lcid switch
		{
			1025 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Arabic), 
			1093 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Bengali), 
			1026 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Bulgarian), 
			1027 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Catalan), 
			2052 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_ChineseSimplified), 
			1028 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_ChineseTraditional), 
			1050 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Croatian), 
			1029 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Czech), 
			1030 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Danish), 
			1043 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Dutch), 
			1033 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_English), 
			1035 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Finnish), 
			1036 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_French), 
			1031 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_German), 
			1032 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Greek), 
			1095 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Gujrati), 
			1037 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Hebrew), 
			1081 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Hindi), 
			1038 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Hungarian), 
			1039 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Icelandic), 
			1057 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Indonesian), 
			1040 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Italian), 
			1041 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Japanese), 
			1099 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Kannada), 
			1042 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Korean), 
			1062 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Latvian), 
			1063 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Lithuanian), 
			1086 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Malay), 
			1100 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Malayalam), 
			1102 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Marathi), 
			1044 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Norwegian), 
			1045 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Polish), 
			1046 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Portugese_B), 
			2070 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Portugese_P), 
			1094 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Punjabi), 
			1048 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Romanian), 
			1049 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Russian), 
			3098 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Serbian_C), 
			2074 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Serbian_L), 
			1051 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Slovak), 
			1060 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Slovenian), 
			3082 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Spanish_S), 
			2058 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Spanish_M), 
			1053 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Swedish), 
			1097 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Tamil), 
			1098 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Telugu), 
			1054 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Thai), 
			1055 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Turkish), 
			1058 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Ukrainian), 
			1056 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Urdu), 
			1066 => Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.AdvancedSearch_Vietnamese), 
			_ => string.Empty, 
		};
	}

	internal static NotesWebApplicationProxy GetLotusProxy()
	{
		SPServiceContext context = SPServiceContext.GetContext(SPServiceApplicationProxyGroup.Default, new SPSiteSubscriptionIdentifier(Guid.Empty));
		return (NotesWebApplicationProxy)context.GetDefaultProxy(typeof(NotesWebApplicationProxy));
	}

	internal static string SuggestNewSSAName()
	{
		HashSet<string> hashSet = new HashSet<string>();
		foreach (SPServiceApplication searchApplication in SearchService.Service.SearchApplications)
		{
			SearchServiceApplication searchServiceApplication = searchApplication as SearchServiceApplication;
			if (searchServiceApplication != null)
			{
				hashSet.Add(searchServiceApplication.Name.ToUpperInvariant());
			}
		}
		string prefix = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_DefaultSSANameTemplate);
		return GetUniqueName(prefix, hashSet);
	}

	internal static string SuggestNewSSAProxyName()
	{
		SPFarm local = SPFarm.Local;
		if (local == null)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.PowerShell_SPFarmNotFound));
		}
		SearchQueryAndSiteSettingsServiceProxy value = local.ServiceProxies.GetValue<SearchQueryAndSiteSettingsServiceProxy>();
		HashSet<string> hashSet = new HashSet<string>();
		if (value != null)
		{
			foreach (SPServiceApplicationProxy applicationProxy in value.ApplicationProxies)
			{
				SearchServiceApplicationProxy searchServiceApplicationProxy = applicationProxy as SearchServiceApplicationProxy;
				if (searchServiceApplicationProxy != null)
				{
					hashSet.Add(searchServiceApplicationProxy.Name.ToUpperInvariant());
				}
			}
		}
		string prefix = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Administration_DefaultSSAProxyNameTemplate);
		return GetUniqueName(prefix, hashSet);
	}

	internal static string GetUniqueName(string prefix, HashSet<string> dictionary)
	{
		if (dictionary == null)
		{
			throw new ArgumentNullException("dictionary");
		}
		if (IsNullOrEmptyString(prefix))
		{
			throw new ArgumentNullException("prefix");
		}
		int num = 1;
		bool flag = false;
		if (prefix.Contains("{0}"))
		{
			flag = true;
		}
		string text = prefix.ToUpperInvariant();
		while (true)
		{
			string text2 = null;
			text2 = ((!flag) ? (text + num.ToString(CultureInfo.InvariantCulture)) : string.Format(CultureInfo.InvariantCulture, text, new object[1] { num }));
			if (!dictionary.Contains(text2))
			{
				break;
			}
			num++;
		}
		if (flag)
		{
			return string.Format(CultureInfo.InvariantCulture, prefix, new object[1] { num });
		}
		return prefix + num.ToString(CultureInfo.InvariantCulture);
	}

	internal static bool IsTopologyChangeInProgress(SearchServiceApplication ssa)
	{
		if ((ssa.ApplicationState & 0x10) != 0 || (ssa.ApplicationState & 0x20) != 0)
		{
			return true;
		}
		return false;
	}

	internal static bool IsHosted()
	{
		try
		{
			SPServiceContext current = SPServiceContext.Current;
			if (current != null)
			{
				SPServiceApplicationProxy defaultProxy = current.GetDefaultProxy(typeof(SearchServiceApplicationProxy));
				if (defaultProxy != null)
				{
					bool flag = SPPartitionOptions.UnPartitioned != SPServiceApplicationProxyUtilities.GetPartitionOptions(defaultProxy);
					ULS.SendTraceTag(1671374u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "SearchAdminUtils::IsHosted - Returning " + flag);
					return flag;
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1671375u, ULSCat.msoulscat_SEARCH_Admin, ex);
		}
		ULS.SendTraceTag(1671376u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "SearchAdminUtils::IsHosted - Could not determine if the SSA is partitioned (i.e. part of a hosted enviroment), returning false");
		return false;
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
