using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Principal;
using System.Threading;
using System.Web;
using BihConsumerInterop;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration.TopologyExport;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Administration.AccessControl;

namespace Microsoft.Office.Server.Search.Administration;

internal class SearchConfigWizard : Microsoft.Office.Server.Search.Administration.AbstractSearchConfigWizard
{
	internal delegate void SearchConfigWizardUpdateDelegate();

	private class SearchConfigWizardException : Exception
	{
		internal SearchConfigWizardException()
		{
		}

		internal SearchConfigWizardException(string message)
			: base(message)
		{
		}

		internal SearchConfigWizardException(string message, Exception innerException)
			: base(message, innerException)
		{
		}
	}

	private const string DashboardPageLinksForYouListKey = "S2_DashboardPageLinksForYouListKey";

	internal const string DatabaseCollation = "Latin1_General_CI_AS_KS_WS";

	private Guid searchAppGuid;

	private Microsoft.Office.Server.Search.Administration.SearchConfigWizardContext scwContext;

	private SearchServiceApplication searchApplication;

	private static BihConsumerInterop.BihConsumerRetail bihConsumer = new BihConsumerInterop.BihConsumerRetail("", "SearchConfigWizard");

	internal Guid NewCreatedSearchAppGuid
	{
		get
		{
			return SCWContext.NewCreatedSearchAppGuid;
		}
		set
		{
			SCWContext.NewCreatedSearchAppGuid = value;
		}
	}

	internal Microsoft.Office.Server.Search.Administration.SearchConfigurationTimerJobStatus TimerJobExitStatus
	{
		get
		{
			return SCWContext.TimerJobExitStatus;
		}
		set
		{
			SCWContext.TimerJobExitStatus = value;
		}
	}

	internal string TimerJobFailureMessage
	{
		get
		{
			return SCWContext.TimerJobFailureMessage;
		}
		set
		{
			SCWContext.TimerJobFailureMessage = value;
		}
	}

	internal Microsoft.Office.Server.Search.Administration.SearchConfigWizardActionType ActionType
	{
		get
		{
			return SCWContext.ActionType;
		}
		set
		{
			SCWContext.ActionType = value;
		}
	}

	internal SPIisWebServiceApplicationPool SearchAdminWebServiceApplicationPool
	{
		get
		{
			return SCWContext.SearchAdminWebServiceApplicationPool;
		}
		set
		{
			SCWContext.SearchAdminWebServiceApplicationPool = value;
		}
	}

	internal SPIisWebServiceApplicationPool SearchManagerWebServiceApplicationPool
	{
		get
		{
			return SCWContext.SearchManagerWebServiceApplicationPool;
		}
		set
		{
			SCWContext.SearchManagerWebServiceApplicationPool = value;
		}
	}

	internal Microsoft.Office.Server.Search.Administration.TopologyScaleSize TopologyScale
	{
		get
		{
			return SCWContext.TopologyScale;
		}
		set
		{
			SCWContext.TopologyScale = value;
		}
	}

	internal string NewSSAName
	{
		get
		{
			return SCWContext.NewSSAName;
		}
		set
		{
			SCWContext.NewSSAName = value;
		}
	}

	internal bool NewSSACloudIndex
	{
		get
		{
			return SCWContext.NewSSACloudIndex;
		}
		set
		{
			SCWContext.NewSSACloudIndex = value;
		}
	}

	internal Microsoft.Office.Server.Search.Administration.SearchConfigWizardSSAType SSAType
	{
		get
		{
			return SCWContext.SSAType;
		}
		set
		{
			scwContext.SSAType = value;
		}
	}

	internal string CollectionName
	{
		get
		{
			return SCWContext.CollectionName;
		}
		set
		{
			SCWContext.CollectionName = value;
		}
	}

	internal string SearchQueryServiceLocations
	{
		get
		{
			return SCWContext.SearchQueryServiceLocations;
		}
		set
		{
			SCWContext.SearchQueryServiceLocations = value;
		}
	}

	internal string SearchAdminServiceLocation
	{
		get
		{
			return SCWContext.SearchAdminServiceLocation;
		}
		set
		{
			SCWContext.SearchAdminServiceLocation = value;
		}
	}

	internal string SearchResourceStoreLocation
	{
		get
		{
			return SCWContext.SearchResourceStoreLocation;
		}
		set
		{
			SCWContext.SearchResourceStoreLocation = value;
		}
	}

	internal string SearchAdminServiceAuthentication
	{
		get
		{
			return SCWContext.SearchAdminServiceAuthentication;
		}
		set
		{
			SCWContext.SearchAdminServiceAuthentication = value;
		}
	}

	internal SearchPerformanceLevel PerformanceLevel
	{
		get
		{
			return SCWContext.PerformanceLevel;
		}
		set
		{
			SCWContext.PerformanceLevel = value;
		}
	}

	internal override Guid SearchAppGuid => searchAppGuid;

	internal override string SearchAppName
	{
		get
		{
			if (searchAppGuid == Guid.Empty)
			{
				return FarmSearchConfigWizard.NewSSAName;
			}
			return SearchApplication.Name;
		}
	}

	internal override SearchServiceApplication SearchApplication
	{
		get
		{
			if (searchApplication == null)
			{
				if (SearchAppGuid == Guid.Empty)
				{
					return null;
				}
				Interlocked.CompareExchange(ref searchApplication, SearchService.Service.SearchApplications.GetValue<SearchServiceApplication>(SearchAppGuid), null);
			}
			return searchApplication;
		}
		set
		{
			searchApplication = value;
			SCWContext.SearchApplication = value;
		}
	}

	internal int ProvisionerPort
	{
		get
		{
			return SCWContext.ProvisionerPort;
		}
		set
		{
			SCWContext.ProvisionerPort = value;
		}
	}

	internal string SearchContactEmail
	{
		get
		{
			string searchContactEmail = SCWContext.SearchContactEmail;
			if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(searchContactEmail) && SearchService.Service != null)
			{
				return SearchService.Service.ContactEmail;
			}
			return searchContactEmail;
		}
		set
		{
			SCWContext.SearchContactEmail = value;
		}
	}

	internal bool IsOSearchAccountSet => !Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(SCWContext.OSearchAccountUsername);

	internal string OSearchAccountUsername
	{
		get
		{
			string text = SCWContext.OSearchAccountUsername;
			if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(text) && SearchService.Service != null)
			{
				SPProcessIdentity processIdentity = SearchService.Service.ProcessIdentity;
				if (processIdentity != null)
				{
					text = processIdentity.Username;
				}
			}
			return text;
		}
		set
		{
			if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(value))
			{
				ULS.SendTraceTag(1684698678u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizard.OSearchAccountUsername.Set cannot take null value.");
				throw new ArgumentNullException("value");
			}
			if (!(value == OSearchAccountUsername))
			{
				SCWContext.OSearchAccountUsername = value;
			}
		}
	}

	internal static string CurrentSearchAccountUsername
	{
		get
		{
			if (SearchService.Service != null)
			{
				SPProcessIdentity processIdentity = SearchService.Service.ProcessIdentity;
				if (processIdentity != null)
				{
					return processIdentity.Username;
				}
			}
			return null;
		}
	}

	internal string ApplicationAccountUsername
	{
		get
		{
			return SCWContext.ApplicationAccountUsername;
		}
		set
		{
			SCWContext.ApplicationAccountUsername = value;
		}
	}

	internal bool UpdatedServiceAccounts
	{
		get
		{
			return SCWContext.UpdatedServiceAccounts;
		}
		set
		{
			SCWContext.UpdatedServiceAccounts = value;
		}
	}

	private Microsoft.Office.Server.Search.Administration.SearchConfigWizardContext SCWContext
	{
		get
		{
			if (scwContext == null)
			{
				Interlocked.CompareExchange(ref scwContext, Microsoft.Office.Server.Search.Administration.SearchConfigWizardContext.GetInstance(SearchAppGuid), null);
			}
			if (scwContext == null)
			{
				CreateSearchConfigWizardContext();
				Interlocked.CompareExchange(ref scwContext, Microsoft.Office.Server.Search.Administration.SearchConfigWizardContext.GetInstance(SearchAppGuid), null);
			}
			return scwContext;
		}
	}

	internal string ProvisioningSSAFailureMessage
	{
		get
		{
			return SCWContext.ProvisioningSSAFailureMessage;
		}
		set
		{
			SCWContext.ProvisioningSSAFailureMessage = value;
		}
	}

	internal static Microsoft.Office.Server.Search.Administration.SearchConfigWizard FarmSearchConfigWizard => new Microsoft.Office.Server.Search.Administration.SearchConfigWizard(Guid.Empty);

	internal bool HasSearchConfigurationTimerJob => GetSearchConfigurationTimerJob() != null;

	internal string SPSearchServiceUsername => OSearchAccountUsername;

	internal SearchConfigWizard(Guid searchAppGuid)
	{
		this.searchAppGuid = searchAppGuid;
	}

	internal void CreateSearchConfigWizardContext()
	{
		Microsoft.Office.Server.Search.Administration.SearchConfigWizardContext instance = Microsoft.Office.Server.Search.Administration.SearchConfigWizardContext.GetInstance(SearchAppGuid);
		if (!(instance != null))
		{
			Microsoft.Office.Server.Search.Administration.SearchConfigWizardContext.Create(SearchAppGuid);
		}
	}

	internal void DeleteSearchConfigWizardContext()
	{
		SCWContext.Delete();
	}

	internal void UpdateContext()
	{
		SCWContext.Update();
	}

	internal void CommitUpdatingServiceAccount()
	{
		bool flag = false;
		SearchService service = SearchService.Service;
		SPProcessIdentity processIdentity = service.ProcessIdentity;
		string oSearchAccountUsername = OSearchAccountUsername;
		IdentityType identityType = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetIdentityType(OSearchAccountUsername);
		if (SPServer.LocalServerRole != SPServerRole.SingleServer && identityType != IdentityType.SpecificUser)
		{
			throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SPSearchServiceInstance_NonBuiltinAccount));
		}
		if (processIdentity.CurrentIdentityType != identityType || !Microsoft.Office.Server.Search.Administration.SearchAdminUtils.AreEquivalent(processIdentity.Username, oSearchAccountUsername, StringComparison.OrdinalIgnoreCase))
		{
			flag = true;
		}
		if (flag)
		{
			processIdentity.CurrentIdentityType = IdentityType.SpecificUser;
			processIdentity.Username = oSearchAccountUsername;
			processIdentity.Update();
			service.Update();
		}
	}

	internal void CommitUpdatingContactEmail()
	{
		SearchService service = SearchService.Service;
		string searchContactEmail = SCWContext.SearchContactEmail;
		if (!Microsoft.Office.Server.Search.Administration.SearchAdminUtils.AreEquivalent(service.ContactEmail, searchContactEmail, StringComparison.OrdinalIgnoreCase))
		{
			service.ContactEmail = searchContactEmail;
			service.Update();
		}
	}

	internal static string ValidateCredentials(string oldUsername, string account, string password)
	{
		account = ((account == null) ? string.Empty : account.Trim());
		password = ((password == null) ? string.Empty : password.Trim());
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(account))
		{
			return null;
		}
		if (SPServer.LocalServerRole != SPServerRole.SingleServer && Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetIdentityType(account) != IdentityType.SpecificUser)
		{
			return Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchServiceInstance_NonBuiltinAccount);
		}
		string result = (string)HttpContext.GetGlobalResourceObject("spadmin", "multipages_apppool_valid_user", CultureInfo.CurrentUICulture);
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(password))
		{
			if (string.Equals(oldUsername, account, StringComparison.OrdinalIgnoreCase))
			{
				return null;
			}
			return result;
		}
		if (WindowsSecurity.ValidateCredentials(account, password, throwIfInvalid: false))
		{
			return null;
		}
		return result;
	}

	internal override void SetProvisionTime(Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId stageId, TimeSpan provisionTime)
	{
		ULS.SendTraceTag(1684699186u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizard.SetProvisionTime stage:{0}; TimeSpan:{1}.", stageId.ToString(), provisionTime.ToString());
		UpdateIgnoreSPUpdatedConcurrencyException("SearchConfigWizard.SetProvisionTime ", delegate
		{
			SCWContext.SetProvisionTime(stageId, provisionTime);
		});
	}

	internal TimeSpan GetProvisionTime(Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId stageId)
	{
		return SCWContext.GetProvisionTime(stageId);
	}

	internal bool ContainsProvisionTime(Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId stageId)
	{
		return SCWContext.ContainsProvisionTime(stageId);
	}

	internal override void SetProvisionStartingTime(Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId stageId, DateTime provisionStartingTime)
	{
		ULS.SendTraceTag(1684699188u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizard.SetProvisionStartingTime stage:{0}; DateTime:{1}.", stageId.ToString(), provisionStartingTime);
		UpdateIgnoreSPUpdatedConcurrencyException("SearchConfigWizard.SetProvisionStartingTime ", delegate
		{
			SCWContext.SetProvisionStartingTime(stageId, provisionStartingTime);
		});
	}

	internal override DateTime GetProvisionStartingTime(Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId stageId)
	{
		return SCWContext.GetProvisionStartingTime(stageId);
	}

	internal bool ContainsProvisionStartingTime(Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId stageId)
	{
		return SCWContext.ContainsProvisionStartingTime(stageId);
	}

	internal static int GetSuggestedLinksDBCount(Microsoft.Office.Server.Search.Administration.TopologyScaleSize scale)
	{
		return 1;
	}

	internal static int GetSuggestedIndexerServerCount(Microsoft.Office.Server.Search.Administration.TopologyScaleSize scale)
	{
		return 1;
	}

	internal static int GetSuggestedDatabaseServerCount(Microsoft.Office.Server.Search.Administration.TopologyScaleSize scale)
	{
		return 1;
	}

	internal static int GetSuggestedQueryServerCount(Microsoft.Office.Server.Search.Administration.TopologyScaleSize scale)
	{
		CheckTopologyScaleSize(scale);
		return (int)scale;
	}

	internal static int GetSuggestedAnalyticsReportingDBCount(Microsoft.Office.Server.Search.Administration.TopologyScaleSize scale)
	{
		return 1;
	}

	internal TopologySettings GetTopologySettings()
	{
		return SCWContext.TopologySettings;
	}

	internal void ClearTopologySettings()
	{
		UpdateIgnoreSPUpdatedConcurrencyException("SearchConfigWizard.ClearTopologySettings ", delegate
		{
			SCWContext.ClearTopologySettings();
		});
	}

	internal void AcceptTopologySuggetion()
	{
		SCWContext.TopologySettings = SuggestTopologySettings(SCWContext.TopologySettings, SCWContext.TopologyScale);
	}

	internal static string GetNewDatabaseServerName()
	{
		return Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetDefaultDBServer();
	}

	internal static string EnsureDatabaseIsClean(string connectionString)
	{
		string text = SspUtility.ValidateNewDatabase(connectionString);
		if (text != null)
		{
			ULS.SendTraceTag(1684699190u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizard.EnsureDatabaseIsClean {0}", text);
			return text;
		}
		SqlConnectionStringBuilder sqlConnectionStringBuilder = new SqlConnectionStringBuilder(connectionString);
		string dataSource = sqlConnectionStringBuilder.DataSource;
		string initialCatalog = sqlConnectionStringBuilder.InitialCatalog;
		string text2 = "Latin1_General_CI_AS_KS_WS";
		ULS.SendTraceTag(1684699191u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "SearchConfigWizard.EnsureDatabaseIsClean");
		SqlSession sqlSession = null;
		try
		{
			using SqlCommand sqlCommand = new SqlCommand("SELECT count(*) from sysobjects where type='P' and category = 0; " + "SELECT count(*) from sysobjects WHERE type = 'U'; " + "SELECT DATABASEPROPERTYEX( @database, 'Collation' ) AS Database_Default_Collation");
			sqlCommand.CommandType = CommandType.Text;
			SqlParameter sqlParameter = sqlCommand.Parameters.Add("@database", SqlDbType.NVarChar, 123);
			sqlParameter.Direction = ParameterDirection.Input;
			sqlParameter.Value = initialCatalog;
			sqlSession = SqlSession.GetSession(connectionString);
			using SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sqlCommand, CommandBehavior.CloseConnection);
			if (!sqlDataReader.Read())
			{
				text = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_EnsureCleanDatabase_FailToReadStoredProcedureRecord), new object[1] { initialCatalog });
				ULS.SendTraceTag(1684699192u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, text);
				return text;
			}
			int @int = sqlDataReader.GetInt32(0);
			if (@int != 0)
			{
				text = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_EnsureCleanDatabase_HasUserDefinedStoredProcedure), new object[3] { initialCatalog, dataSource, @int });
				ULS.SendTraceTag(1684699193u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, text);
				return text;
			}
			ULS.SendTraceTag(1684699440u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "No user-defined stored procedures for database {0} at server {1}", initialCatalog, dataSource);
			if (!sqlDataReader.NextResult() || !sqlDataReader.Read())
			{
				text = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_EnsureCleanDatabase_FailToReadUserTableRecord), new object[1] { initialCatalog });
				ULS.SendTraceTag(1684699441u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, text);
				return text;
			}
			int int2 = sqlDataReader.GetInt32(0);
			if (int2 != 0)
			{
				text = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_EnsureCleanDatabase_HasUserDefinedTable), new object[3] { initialCatalog, dataSource, int2 });
				ULS.SendTraceTag(1684699442u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, text);
				return text;
			}
			ULS.SendTraceTag(1684699443u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "No user-defined tables for database {0} at connectionstring {1}", initialCatalog, dataSource);
			if (!sqlDataReader.NextResult() || !sqlDataReader.Read())
			{
				text = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_EnsureCleanDatabase_FailToReadCollation), new object[1] { initialCatalog });
				ULS.SendTraceTag(1684699444u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, text);
				return text;
			}
			string text3 = sqlDataReader.GetString(0);
			if (string.Compare(text3, text2, ignoreCase: true, CultureInfo.InvariantCulture) != 0)
			{
				text = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_EnsureCleanDatabase_HasWrongCollation), initialCatalog, dataSource, text2, text3);
				ULS.SendTraceTag(1684699445u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, text);
				return text;
			}
			ULS.SendTraceTag(1684699446u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "This database {0} at server {1} is existing, is clean, and is collation type {2}", initialCatalog, dataSource, text2);
			return null;
		}
		catch (SqlException ex)
		{
			ULS.SendExceptionTag(1684699447u, ULSCat.msoulscat_SEARCH_Admin, ex, "SearchConfigWizard.EnsureCleanDatabase");
			return null;
		}
		finally
		{
			sqlSession?.ClearPool();
			ULS.SendTraceTag(1684699448u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "SearchConfigWizard.EnsureCleanDatabase leave.");
		}
	}

	internal static bool IsValidAdminTopologySettings(AdminTopologySettings adminTopologySettings)
	{
		if (adminTopologySettings == null)
		{
			return false;
		}
		if (!IsValidServerName(adminTopologySettings.AdminComponentServer))
		{
			return false;
		}
		if (!IsValidDatabaseSettings(adminTopologySettings.AdminDatabase, SharedDatabaseType.SearchAdminDatabase))
		{
			return false;
		}
		return true;
	}

	internal static bool IsValidDatabaseSettings(DatabaseSettings databaseSettings, SharedDatabaseType sharedDBType)
	{
		if (databaseSettings == null)
		{
			return false;
		}
		if (!IsValidDatabaseServer(databaseSettings.Server))
		{
			return false;
		}
		if (!IsValidDatabaseLogin(databaseSettings, sharedDBType))
		{
			return false;
		}
		if (!IsValidDatabaseFailover(databaseSettings))
		{
			return false;
		}
		return true;
	}

	internal static bool IsValidDatabaseFailover(DatabaseSettings databaseSettings)
	{
		if (databaseSettings == null)
		{
			return false;
		}
		return true;
	}

	internal static bool IsValidDatabaseLogin(DatabaseSettings databaseSettings, SharedDatabaseType sharedDBType)
	{
		string connectionString = MakeConnectionString(databaseSettings.Server, databaseSettings.Name, databaseSettings.Username, databaseSettings.Password);
		string text = SspUtility.ValidateNewOrExistingDatabase(connectionString, sharedDBType);
		if (text == null)
		{
			return true;
		}
		return false;
	}

	internal static string MakeConnectionString(string server, string database, string username, string password)
	{
		SqlConnectionStringBuilder sqlConnectionStringBuilder = new SqlConnectionStringBuilder();
		sqlConnectionStringBuilder.DataSource = server;
		sqlConnectionStringBuilder.InitialCatalog = database;
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(username))
		{
			sqlConnectionStringBuilder.IntegratedSecurity = true;
		}
		else
		{
			sqlConnectionStringBuilder.IntegratedSecurity = false;
			sqlConnectionStringBuilder.UserID = username;
			sqlConnectionStringBuilder.Password = (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(password) ? string.Empty : password);
		}
		return sqlConnectionStringBuilder.ConnectionString;
	}

	internal static bool IsValidDatabaseServer(string dbServer)
	{
		return !Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(dbServer);
	}

	internal static bool IsValidServerName(string serverName)
	{
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(serverName))
		{
			return false;
		}
		return null != SPFarm.Local.Servers.GetValue<SPServer>(serverName);
	}

	internal static bool IsValidLinksStoreSettings(LinksStoreSettings linksStoreSettings)
	{
		if (linksStoreSettings == null)
		{
			return false;
		}
		return IsValidDatabaseSettings(linksStoreSettings.Database, SharedDatabaseType.SearchLinksDatabase);
	}

	internal static bool IsValidCrawlComponentSettings(CrawlComponentSettings crawlComponentSettings)
	{
		if (crawlComponentSettings == null)
		{
			return false;
		}
		if (!IsValidServerName(crawlComponentSettings.ServerName))
		{
			return false;
		}
		string failureMessage = string.Empty;
		if (!IsValidServerLocalShare(crawlComponentSettings.ServerName, crawlComponentSettings.IndexLocation, ref failureMessage))
		{
			return false;
		}
		return true;
	}

	internal static bool IsValidAnalyticsReportingStoreSettings(AnalyticsReportingStoreSettings analyticsReportingStoreSettings)
	{
		if (analyticsReportingStoreSettings == null)
		{
			return false;
		}
		return IsValidDatabaseSettings(analyticsReportingStoreSettings.Database, SharedDatabaseType.SearchAnalyticsReportingDatabase);
	}

	internal static bool IsValidServerLocalShare(string server, string localdir, ref string failureMessage)
	{
		string text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_InvalidLocalDir);
		failureMessage = string.Empty;
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(server) || Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(localdir))
		{
			failureMessage = text;
			return false;
		}
		SPServer value = SPFarm.Local.Servers.GetValue<SPServer>(server);
		if (value == null)
		{
			failureMessage = text;
			return false;
		}
		try
		{
			Microsoft.Office.Server.Search.Administration.SearchApiFactory.CreateSearchApi(value).ValidateApplicationPath(localdir, int.Parse("60000000", CultureInfo.InvariantCulture));
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1684699449u, ULSCat.msoulscat_SEARCH_Admin, ex, "Error occured when executing IsValidServerLocalShare():");
			failureMessage = ex.Message;
			return false;
		}
		return true;
	}

	internal static TopologySettings SuggestTopologySettings(TopologySettings current, Microsoft.Office.Server.Search.Administration.TopologyScaleSize scale)
	{
		CheckTopologyScaleSize(scale);
		TopologySettings topologySettings = ((current != null) ? new TopologySettings(current.ToXml(TopologySettingsXmlOptions.WriteForTopolgyUI)) : new TopologySettings());
		SuggestAdminComponent(topologySettings);
		SuggestSearchSettingsDatabase(topologySettings);
		int num = GetSuggestedIndexerServerCount(scale) - topologySettings.CrawlTopology.CrawlComponents.Count;
		int num2 = GetSuggestedAnalyticsReportingDBCount(scale) - topologySettings.AnalyticsReportingStoreCollection.AnalyticsReportingStores.Count;
		int num3 = GetSuggestedLinksDBCount(scale) - topologySettings.CrawlTopology.LinksStores.Count;
		for (int i = 0; i < num; i++)
		{
			AddNewIndexComponent(topologySettings);
		}
		for (int j = 0; j < num2; j++)
		{
			AddNewAnalyticsReportingDB(topologySettings);
		}
		for (int k = 0; k < num3; k++)
		{
			AddNewLinksDB(topologySettings);
		}
		return topologySettings;
	}

	internal static string GetNewIndexDatabaseName(TopologySettings topologySettings)
	{
		if (topologySettings == null)
		{
			throw new ArgumentNullException("topologySettings");
		}
		HashSet<string> hashSet = new HashSet<string>();
		foreach (CrawlStoreSettings crawlStore in topologySettings.CrawlTopology.CrawlStores)
		{
			hashSet.Add(crawlStore.Database.Name.ToUpperInvariant());
		}
		return Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetUniqueName("SearchCrawlDB", hashSet);
	}

	internal static string GetNewLinksDatabaseName(TopologySettings topologySettings)
	{
		if (topologySettings == null)
		{
			throw new ArgumentNullException("topologySettings");
		}
		HashSet<string> hashSet = new HashSet<string>();
		foreach (LinksStoreSettings linksStore in topologySettings.CrawlTopology.LinksStores)
		{
			hashSet.Add(linksStore.Database.Name.ToUpperInvariant());
		}
		return Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetUniqueName("SearchLinksDB", hashSet);
	}

	internal static string GetNewAnalyticsReportingDatabaseName(TopologySettings topologySettings)
	{
		if (topologySettings == null)
		{
			throw new ArgumentNullException("topologySettings");
		}
		HashSet<string> hashSet = new HashSet<string>();
		foreach (AnalyticsReportingStoreSettings analyticsReportingStore in topologySettings.AnalyticsReportingStoreCollection.AnalyticsReportingStores)
		{
			hashSet.Add(analyticsReportingStore.Database.Name.ToUpperInvariant());
		}
		return Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetUniqueName("SearchAnalyticsReportingDB", hashSet);
	}

	internal void RefreshContext()
	{
		if (SCWContext == null)
		{
			ArgumentNullException ex = new ArgumentNullException("SCWContext");
			ULS.SendExceptionTag(1684746290u, ULSCat.msoulscat_SEARCH_Admin, ex);
			throw ex;
		}
		scwContext = (Microsoft.Office.Server.Search.Administration.SearchConfigWizardContext)SCWContext.Clone();
	}

	internal void UpdateIgnoreSPUpdatedConcurrencyException(string description, SearchConfigWizardUpdateDelegate updateDelegate)
	{
		UpdateIgnoreSPUpdatedConcurrencyException(description, updateDelegate, this);
	}

	internal void RunIgnoreSPUpdatedConcurrencyException(string description, SearchConfigWizardUpdateDelegate updateDelegate)
	{
		UpdateIgnoreSPUpdatedConcurrencyException(description, updateDelegate, null);
	}

	private void UpdateIgnoreSPUpdatedConcurrencyException(string description, SearchConfigWizardUpdateDelegate updateDelegate, Microsoft.Office.Server.Search.Administration.SearchConfigWizard searchConfigWizardToUpdate)
	{
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(description))
		{
			ArgumentNullException ex = new ArgumentNullException("description");
			ULS.SendExceptionTag(1684746291u, ULSCat.msoulscat_SEARCH_Admin, ex);
			throw ex;
		}
		if (updateDelegate == null)
		{
			ArgumentNullException ex2 = new ArgumentNullException("updateDelegate");
			ULS.SendExceptionTag(1684746292u, ULSCat.msoulscat_SEARCH_Admin, ex2);
			throw ex2;
		}
		int num = 3;
		while (num > 0)
		{
			num--;
			try
			{
				updateDelegate();
				searchConfigWizardToUpdate?.Update();
				break;
			}
			catch (SPUpdatedConcurrencyException ex3)
			{
				if (num == 0)
				{
					ULS.SendExceptionTag(1684746293u, ULSCat.msoulscat_SEARCH_Admin, ex3, description + ": failed to update after retried. Throw Exception.");
					throw;
				}
				ULS.SendTraceTag(1684746294u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, description + ": Ignore SPUpdatedConcurrencyException and will try again.");
				if (searchConfigWizardToUpdate != null)
				{
					ULS.SendTraceTag(1684746295u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, description + ": calls SearchConfigWizard.RefreshContext");
					searchConfigWizardToUpdate.RefreshContext();
				}
			}
		}
	}

	private static void AddNewIndexComponent(TopologySettings topologySettings)
	{
		AddNewIndexDB(topologySettings);
		AddNewIndexComponentNewServer(topologySettings);
	}

	private static void AddNewIndexComponentNewServer(TopologySettings topologySettings)
	{
		CrawlComponentSettings crawlComponentSettings = new CrawlComponentSettings();
		crawlComponentSettings.ServerName = GetNewIndexServerName();
		crawlComponentSettings.IndexLocation = GetNewLocalIndexDir(crawlComponentSettings.ServerName);
		topologySettings.CrawlTopology.CrawlComponents.Add(crawlComponentSettings);
	}

	internal static string GetNewLocalIndexDir(string server)
	{
		string text = GetDefaultIndexLocation(server);
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(text))
		{
			text = string.Format(CultureInfo.InvariantCulture, "{0}:\\index", new object[1] { GetSystemDrive(server) });
		}
		return text;
	}

	internal static string GetNewLocalQueryDir(string server)
	{
		string text = GetDefaultIndexLocation(server);
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(text))
		{
			text = string.Format(CultureInfo.InvariantCulture, "{0}:\\query", new object[1] { GetSystemDrive(server) });
		}
		return text;
	}

	private static string GetDefaultIndexLocation(string server)
	{
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(server))
		{
			ArgumentNullException ex = new ArgumentNullException("server");
			ULS.SendExceptionTag(1684746351u, ULSCat.msoulscat_SEARCH_Admin, ex, "GetDefaultIndexLocation failed due to null server parameter.");
			throw ex;
		}
		SPServer sPServer = SPFarm.Local.Servers[server];
		if (sPServer == null)
		{
			ArgumentNullException ex2 = new ArgumentNullException("spServer");
			ULS.SendExceptionTag(1684746352u, ULSCat.msoulscat_SEARCH_Admin, ex2, "GetDefaultIndexLocation failed due to null spServer.");
			throw ex2;
		}
		SearchServiceInstance value = sPServer.ServiceInstances.GetValue<SearchServiceInstance>();
		if (value == null)
		{
			ArgumentNullException ex3 = new ArgumentNullException("searchServiceInstance");
			ULS.SendExceptionTag(1684746353u, ULSCat.msoulscat_SEARCH_Admin, ex3, "GetDefaultIndexLocation failed due to null searchServiceInstance.");
			throw ex3;
		}
		return value.DefaultIndexLocation;
	}

	private static string GetSystemDrive(string server)
	{
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(server))
		{
			ArgumentNullException ex = new ArgumentNullException("server");
			ULS.SendExceptionTag(1684746354u, ULSCat.msoulscat_SEARCH_Admin, ex, "GetSystemDrive failed due to null server parameter.");
			throw ex;
		}
		SPServer server2 = SPFarm.Local.Servers[server];
		Microsoft.Office.Server.Search.Administration.SearchApi searchApi = Microsoft.Office.Server.Search.Administration.SearchApiFactory.CreateSearchApi(server2);
		if (searchApi == null)
		{
			ArgumentNullException ex2 = new ArgumentNullException("searchApi");
			ULS.SendExceptionTag(1684746355u, ULSCat.msoulscat_SEARCH_Admin, ex2, "GetSystemDrive failed due to null searchApi.");
			throw ex2;
		}
		return searchApi.SystemDrive;
	}

	private static CrawlStoreSettings AddNewIndexDB(TopologySettings topologySettings)
	{
		CrawlStoreSettings crawlStoreSettings = new CrawlStoreSettings();
		crawlStoreSettings.Database = new DatabaseSettings();
		crawlStoreSettings.Database.Server = GetNewDatabaseServerName();
		crawlStoreSettings.Database.Name = GetNewIndexDatabaseName(topologySettings);
		topologySettings.CrawlTopology.CrawlStores.Add(crawlStoreSettings);
		return crawlStoreSettings;
	}

	private static LinksStoreSettings AddNewLinksDB(TopologySettings topologySettings)
	{
		LinksStoreSettings linksStoreSettings = new LinksStoreSettings();
		linksStoreSettings.Database = new DatabaseSettings();
		linksStoreSettings.Database.Server = GetNewDatabaseServerName();
		linksStoreSettings.Database.Name = GetNewLinksDatabaseName(topologySettings);
		topologySettings.CrawlTopology.LinksStores.Add(linksStoreSettings);
		return linksStoreSettings;
	}

	private static AnalyticsReportingStoreSettings AddNewAnalyticsReportingDB(TopologySettings topologySettings)
	{
		AnalyticsReportingStoreSettings analyticsReportingStoreSettings = new AnalyticsReportingStoreSettings();
		analyticsReportingStoreSettings.Database = new DatabaseSettings();
		analyticsReportingStoreSettings.Database.Server = GetNewDatabaseServerName();
		analyticsReportingStoreSettings.Database.Name = GetNewAnalyticsReportingDatabaseName(topologySettings);
		topologySettings.AnalyticsReportingStoreCollection.AnalyticsReportingStores.Add(analyticsReportingStoreSettings);
		return analyticsReportingStoreSettings;
	}

	private static string GetNewIndexServerName()
	{
		return SPServer.Local.Name;
	}

	private static string GetNewQueryServerName()
	{
		return SPServer.Local.Name;
	}

	private static void SuggestAdminComponent(TopologySettings suggestedTopology)
	{
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(suggestedTopology.AdminTopology.AdminComponentServer))
		{
			suggestedTopology.AdminTopology.AdminComponentServer = GetNewAdminComponentServer();
		}
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(suggestedTopology.AdminTopology.AdminDatabase.Server) || Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(suggestedTopology.AdminTopology.AdminDatabase.Server))
		{
			suggestedTopology.AdminTopology.AdminDatabase.Username = null;
			suggestedTopology.AdminTopology.AdminDatabase.Password = null;
		}
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(suggestedTopology.AdminTopology.AdminDatabase.Server))
		{
			suggestedTopology.AdminTopology.AdminDatabase.Server = GetNewAminComponentDBServer();
		}
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(suggestedTopology.AdminTopology.AdminDatabase.Name))
		{
			suggestedTopology.AdminTopology.AdminDatabase.Name = GetNewAminComponentDBName();
		}
	}

	private static void SuggestSearchSettingsDatabase(TopologySettings suggestedTopology)
	{
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(suggestedTopology.SearchSettingsTopology.Database.Server) || Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(suggestedTopology.SearchSettingsTopology.Database.Name))
		{
			suggestedTopology.SearchSettingsTopology.Database.Username = null;
			suggestedTopology.SearchSettingsTopology.Database.Password = null;
		}
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(suggestedTopology.SearchSettingsTopology.Database.Server))
		{
			suggestedTopology.SearchSettingsTopology.Database.Server = Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetDefaultDBServer();
		}
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(suggestedTopology.SearchSettingsTopology.Database.Name))
		{
			suggestedTopology.SearchSettingsTopology.Database.Name = GetNewSearchSettingsDBName();
		}
	}

	private static string GetNewSearchSettingsDBName()
	{
		return "SearchSettingsDB";
	}

	private static string GetNewAminComponentDBName()
	{
		return "SearchAdminDB";
	}

	private static string GetNewAminComponentDBServer()
	{
		return Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetDefaultDBServer();
	}

	private static string GetNewAdminComponentServer()
	{
		if (SPServer.Local == null)
		{
			return string.Empty;
		}
		if (SPServer.Local.Role != SPServerRole.WebFrontEnd)
		{
			return SPServer.Local.Name;
		}
		foreach (SPServer server in SPFarm.Local.Servers)
		{
			if (server.Role != SPServerRole.WebFrontEnd)
			{
				SPWebServiceInstance value = server.ServiceInstances.GetValue<SPWebServiceInstance>("WSS_Administration");
				if (value != null && value.Status == SPObjectStatus.Online)
				{
					return server.Name;
				}
			}
		}
		return string.Empty;
	}

	private static void CheckTopologyScaleSize(Microsoft.Office.Server.Search.Administration.TopologyScaleSize scale)
	{
		if (scale == Microsoft.Office.Server.Search.Administration.TopologyScaleSize.TopologyScaleFirst || scale == Microsoft.Office.Server.Search.Administration.TopologyScaleSize.TopologyScaleLast)
		{
			throw new ArgumentOutOfRangeException("scale", scale, string.Empty);
		}
	}

	internal Microsoft.Office.Server.Search.Administration.SearchConfigurationJobDefinition GetSearchConfigurationTimerJob()
	{
		return null;
	}

	internal override List<Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId> GetSearchConfigurationActionList()
	{
		List<Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId> list = new List<Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId>();
		switch (ActionType)
		{
		case Microsoft.Office.Server.Search.Administration.SearchConfigWizardActionType.CreateNewSSA:
			list.Add(Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId.SearchService);
			list.Add(Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId.SearchServiceApplication);
			break;
		case Microsoft.Office.Server.Search.Administration.SearchConfigWizardActionType.ExtendTopology:
			list.Add(Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId.SearchServiceApplication);
			break;
		case Microsoft.Office.Server.Search.Administration.SearchConfigWizardActionType.UpdateProperty:
			list.Add(Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId.UpdateProperty);
			break;
		default:
			throw new NotSupportedException();
		}
		return list;
	}

	internal override void UpdateProperties()
	{
		if (SearchApplication == null)
		{
			throw new ArgumentNullException("SearchApplication");
		}
		if (SearchManagerWebServiceApplicationPool != null)
		{
			try
			{
				if (SearchApplication.ApplicationPool == null || SearchApplication.ApplicationPool.Name != SearchManagerWebServiceApplicationPool.Name)
				{
					Microsoft.Office.Server.Search.Administration.SearchAdminUtils.UpdateIgnoreSPUpdatedConcurrencyException("Update the application pool for SearchServiceApplication", delegate
					{
						SearchApplication.ApplicationPool = SearchManagerWebServiceApplicationPool;
						SearchApplication.Update();
						SearchApplication.Provision();
					}, delegate
					{
						SearchApplication = SearchApplication.Clone() as SearchServiceApplication;
					});
				}
			}
			finally
			{
				UpdateIgnoreSPUpdatedConcurrencyException("SearchConfigWizard.UpdateProperties: reset SearchManagerWebServiceApplicationPool to null.", delegate
				{
					SearchManagerWebServiceApplicationPool = null;
				});
			}
		}
		if (SearchAdminWebServiceApplicationPool != null)
		{
			try
			{
				Microsoft.Office.Server.Search.Administration.SearchAdminWebServiceApplication searchAdminWebServiceApp = Microsoft.Office.Server.Search.Administration.SearchAdminWebService.GetApplication(SearchApplication);
				SPIisWebServiceApplicationPool sPIisWebServiceApplicationPool = null;
				if (searchAdminWebServiceApp != null)
				{
					sPIisWebServiceApplicationPool = searchAdminWebServiceApp.ApplicationPool;
				}
				if (sPIisWebServiceApplicationPool == null || sPIisWebServiceApplicationPool.Name != SearchAdminWebServiceApplicationPool.Name)
				{
					Microsoft.Office.Server.Search.Administration.SearchAdminUtils.UpdateIgnoreSPUpdatedConcurrencyException("Update the search admin web service application pool for SearchServiceApplication", delegate
					{
						searchAdminWebServiceApp.ApplicationPool = SearchAdminWebServiceApplicationPool;
						searchAdminWebServiceApp.Update();
						searchAdminWebServiceApp.Provision();
					}, delegate
					{
						searchAdminWebServiceApp = searchAdminWebServiceApp;
					});
				}
			}
			finally
			{
				UpdateIgnoreSPUpdatedConcurrencyException("SearchConfigWizard.UpdateProperties: reset SearchAdminWebServiceApplicationPool to null.", delegate
				{
					SearchAdminWebServiceApplicationPool = null;
				});
			}
		}
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsMOSSEnterpriseSKU())
		{
			UpdateFastSearchSpecificProperties();
		}
	}

	private void UpdateFastSearchSpecificProperties()
	{
		UpdateExtendedQueryProperties(newSSA: false);
	}

	internal string ValidateTopologyDatabase(string database, string server, string connectionString, SharedDatabaseType sharedDatabaseType, bool isNewDB, int currentIndex)
	{
		string text = null;
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(database) || Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(database.Trim()))
		{
			text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_ValidateTopologyDatabase_NullDatabaseName);
			ULS.SendTraceTag(1684746356u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizard.ValidateTopologyDatabase failed: {0}.", text);
			return text;
		}
		if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(server) || Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(server.Trim()))
		{
			text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_ValidateTopologyDatabase_NullDatabaseServer);
			ULS.SendTraceTag(1684746357u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizard.ValidateTopologyDatabase failed: {0}.", text);
			return text;
		}
		switch (sharedDatabaseType)
		{
		case SharedDatabaseType.SearchDatabase:
		case SharedDatabaseType.SearchGathererDatabase:
		case SharedDatabaseType.SearchAdminDatabase:
		case SharedDatabaseType.SearchAnalyticsReportingDatabase:
		case SharedDatabaseType.SearchLinksDatabase:
		case SharedDatabaseType.SearchSettingsDatabase:
		{
			ULS.SendTraceTag(1684746358u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "SearchConfigWizard.ValidateTopologyDatabase sharedDatabaseType is {0}.", sharedDatabaseType.ToString());
			TopologySettings topologySettings = GetTopologySettings();
			if (!isNewDB && (sharedDatabaseType == SharedDatabaseType.SearchGathererDatabase || sharedDatabaseType == SharedDatabaseType.SearchAnalyticsReportingDatabase || sharedDatabaseType == SharedDatabaseType.SearchLinksDatabase))
			{
				int num = 0;
				switch (sharedDatabaseType)
				{
				case SharedDatabaseType.SearchGathererDatabase:
					num = topologySettings.CrawlTopology.CrawlStores.Count;
					break;
				case SharedDatabaseType.SearchAnalyticsReportingDatabase:
					num = topologySettings.AnalyticsReportingStoreCollection.AnalyticsReportingStores.Count;
					break;
				case SharedDatabaseType.SearchLinksDatabase:
					num = topologySettings.CrawlTopology.LinksStores.Count;
					break;
				}
				if (currentIndex < 0 || currentIndex >= num)
				{
					string message = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_ValidateTopologyDatabase_InvalidCurrentIndex), new object[3]
					{
						currentIndex,
						sharedDatabaseType.ToString(),
						num
					});
					ArgumentOutOfRangeException ex2 = new ArgumentOutOfRangeException("currentIndex", currentIndex, message);
					ULS.SendExceptionTag(1684746360u, ULSCat.msoulscat_SEARCH_Admin, ex2);
					throw ex2;
				}
			}
			List<DatabaseSettings> list = new List<DatabaseSettings>();
			if (sharedDatabaseType != SharedDatabaseType.SearchAdminDatabase)
			{
				list.Add(topologySettings.AdminTopology.AdminDatabase);
			}
			if (sharedDatabaseType != SharedDatabaseType.SearchSettingsDatabase)
			{
				list.Add(topologySettings.SearchSettingsTopology.Database);
			}
			for (int i = 0; i < topologySettings.CrawlTopology.CrawlStores.Count; i++)
			{
				if (isNewDB || sharedDatabaseType != SharedDatabaseType.SearchGathererDatabase || i != currentIndex)
				{
					list.Add(topologySettings.CrawlTopology.CrawlStores[i].Database);
				}
			}
			for (int j = 0; j < topologySettings.CrawlTopology.LinksStores.Count; j++)
			{
				if (isNewDB || sharedDatabaseType != SharedDatabaseType.SearchLinksDatabase || j != currentIndex)
				{
					list.Add(topologySettings.CrawlTopology.LinksStores[j].Database);
				}
			}
			for (int k = 0; k < topologySettings.AnalyticsReportingStoreCollection.AnalyticsReportingStores.Count; k++)
			{
				if (isNewDB || sharedDatabaseType != SharedDatabaseType.SearchAnalyticsReportingDatabase || k != currentIndex)
				{
					list.Add(topologySettings.AnalyticsReportingStoreCollection.AnalyticsReportingStores[k].Database);
				}
			}
			string a = (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(server) ? database : (server + "\\" + database));
			foreach (DatabaseSettings item in list)
			{
				if (string.Equals(a, item.FullName, StringComparison.OrdinalIgnoreCase))
				{
					text = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_ValidateTopologyDatabase_DuplicateDatabaseError), new object[2] { database, server });
					ULS.SendTraceTag(1684746361u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, text);
					return text;
				}
			}
			ULS.SendTraceTag(1684746362u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "SearchConfigWizard.ValidateTopologyDatabase the database {0} at server {1} does not have a duplicate in current topology. SearchAppId:{2}", database, server, SearchAppGuid.ToString());
			if (DatabaseExistsInSearchTopology(database, server, out var sharedDatabaseType2))
			{
				if (sharedDatabaseType2 == sharedDatabaseType)
				{
					text = SspUtility.ValidateExistingDatabase(connectionString);
					if (text != null)
					{
						text = SspUtility.ValidateNewOrExistingDatabase(connectionString, sharedDatabaseType);
					}
				}
				else
				{
					text = string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_ValidateTopologyDatabase_ExistingDBTypeNotMatch), database, server, sharedDatabaseType2.ToString(), sharedDatabaseType.ToString());
				}
			}
			else
			{
				text = EnsureDatabaseIsClean(connectionString);
			}
			ULS.SendTraceTag(1684746544u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, text);
			return text;
		}
		default:
		{
			ArgumentOutOfRangeException ex = new ArgumentOutOfRangeException("sharedDatabaseType", sharedDatabaseType, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_ValidateTopologyDatabase_InvalidSharedDatabaseType));
			ULS.SendExceptionTag(1684746359u, ULSCat.msoulscat_SEARCH_Admin, ex);
			throw ex;
		}
		}
	}

	private bool DatabaseExistsInSearchTopology(string database, string server, out SharedDatabaseType sharedDatabaseType)
	{
		if (SearchAppGuid == Guid.Empty)
		{
			sharedDatabaseType = SharedDatabaseType.None;
			ULS.SendTraceTag(1684746547u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "This is creating new SSA. All databases should not exist.");
			return false;
		}
		TopologySettings topologySettings = new TopologySettings(SearchApplication);
		string a = (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(server) ? database : (server + "\\" + database));
		if (string.Equals(a, topologySettings.AdminTopology.AdminDatabase.FullName, StringComparison.OrdinalIgnoreCase))
		{
			sharedDatabaseType = SharedDatabaseType.SearchAdminDatabase;
			ULS.SendTraceTag(1684746548u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "The database {0} of type {1} at server {2} exists in {3}'s topology.", database, sharedDatabaseType.ToString(), server, SearchAppName);
			return true;
		}
		if (string.Equals(a, topologySettings.SearchSettingsTopology.Database.FullName, StringComparison.OrdinalIgnoreCase))
		{
			sharedDatabaseType = SharedDatabaseType.SearchSettingsDatabase;
			ULS.SendTraceTag(6162512u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "The database {0} of type {1} at server {2} exists in {3}'s topology.", database, sharedDatabaseType.ToString(), server, SearchAppName);
			return true;
		}
		foreach (CrawlStoreSettings crawlStore in topologySettings.CrawlTopology.CrawlStores)
		{
			if (string.Equals(a, crawlStore.Database.FullName, StringComparison.OrdinalIgnoreCase))
			{
				sharedDatabaseType = SharedDatabaseType.SearchGathererDatabase;
				ULS.SendTraceTag(1684746549u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "The database {0} of type {1} at server {2} exists in {3}'s topology.", database, sharedDatabaseType.ToString(), server, SearchAppName);
				return true;
			}
		}
		foreach (LinksStoreSettings linksStore in topologySettings.CrawlTopology.LinksStores)
		{
			if (string.Equals(a, linksStore.Database.FullName, StringComparison.OrdinalIgnoreCase))
			{
				sharedDatabaseType = SharedDatabaseType.SearchLinksDatabase;
				ULS.SendTraceTag(1835693368u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "The database {0} of type {1} at server {2} exists in {3}'s topology.", database, sharedDatabaseType.ToString(), server, SearchAppName);
				return true;
			}
		}
		foreach (AnalyticsReportingStoreSettings analyticsReportingStore in topologySettings.AnalyticsReportingStoreCollection.AnalyticsReportingStores)
		{
			if (string.Equals(a, analyticsReportingStore.Database.FullName, StringComparison.OrdinalIgnoreCase))
			{
				sharedDatabaseType = SharedDatabaseType.SearchAnalyticsReportingDatabase;
				ULS.SendTraceTag(1835693369u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "The database {0} of type {1} at server {2} exists in {3}'s topology.", database, sharedDatabaseType.ToString(), server, SearchAppName);
				return true;
			}
		}
		sharedDatabaseType = SharedDatabaseType.None;
		ULS.SendTraceTag(1684746551u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "The database {0} at server {1} does NOT exist in {2}'s topology.", database, server, SearchAppName);
		return false;
	}

	internal override SearchServiceApplication ProvisionSearchServiceApplication()
	{
		UpdateIgnoreSPUpdatedConcurrencyException("Set ProvisioningSSAFailureMessage to String.Empty.", delegate
		{
			ProvisioningSSAFailureMessage = string.Empty;
		});
		bihConsumer.BehaveAndThrow("ProvisionSSPException", new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_BIH_ProvisionSSP)));
		if (SearchAppGuid == Guid.Empty)
		{
			ULS.SendTraceTag(1684746594u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizard.ProvisionSearchServiceApplication: create new SSA with name: {0}.", NewSSAName);
			CreateSearchApp();
		}
		else
		{
			ULS.SendTraceTag(1684746595u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizard.ProvisionSearchServiceApplication: extend the topology of existing SSA: {0}.", SearchApplication.Name);
			UpdateSearchApp();
		}
		Microsoft.Office.Server.Search.Administration.SearchConfigWizard searchConfigWizard = new Microsoft.Office.Server.Search.Administration.SearchConfigWizard(SearchApplication.Id);
		searchConfigWizard.CreateSearchConfigWizardContext();
		ULS.SendTraceTag(1684746596u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizard.ProvisionSearchServiceApplication returned SearchApplication with Id {0}.", SearchApplication.Id);
		searchApplication = (SearchServiceApplication)SearchApplication.Clone();
		return searchApplication;
	}

	private void StopUnusedSearchServiceInstances()
	{
		Dictionary<Guid, SearchServiceInstance> dictionary = new Dictionary<Guid, SearchServiceInstance>();
		foreach (SPServiceInstance instance in SearchService.Service.Instances)
		{
			SearchServiceInstance searchServiceInstance = instance as SearchServiceInstance;
			if (!(searchServiceInstance == null) && searchServiceInstance.Status == SPObjectStatus.Online)
			{
				dictionary.Add(searchServiceInstance.Id, searchServiceInstance);
			}
		}
		foreach (SPServiceApplication application in SearchApplication.Service.Applications)
		{
			SearchServiceApplication searchServiceApplication = application as SearchServiceApplication;
			if (searchServiceApplication == null)
			{
				continue;
			}
			foreach (SearchServiceInstance item in Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetServiceInstancesForApplication(searchServiceApplication))
			{
				if (dictionary.ContainsKey(item.Id))
				{
					dictionary.Remove(item.Id);
				}
			}
		}
		foreach (SearchServiceInstance value in dictionary.Values)
		{
			ULS.SendTraceTag(1714911852u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "SearchConfigWizard.StopSearchServiceInstnaces: Creating timer job to stop Search Service on {1} as it is not used by any search application.", value.Server.Name);
			SPServiceInstanceJobDefinition sPServiceInstanceJobDefinition = new SPServiceInstanceJobDefinition(value, provision: false);
			sPServiceInstanceJobDefinition.Update(ensure: true);
		}
	}

	internal override void UpdateSearchService()
	{
		CommitUpdatingServiceAccount();
	}

	internal void UpdatePerformanceLevel()
	{
		SearchService local = SearchService.Local;
		if (local == null)
		{
			ArgumentNullException ex = new ArgumentNullException("SearchService.Local");
			ULS.SendExceptionTag(1684746597u, ULSCat.msoulscat_SEARCH_Admin, ex, "SearchConfigWizard.UpdatePerformanceLevel finds a null SearchService.Local.");
			throw ex;
		}
		SearchPerformanceLevel perfLevel = FarmSearchConfigWizard.PerformanceLevel;
		if (local.PerformanceLevel != perfLevel)
		{
			ULS.SendTraceTag(1684746598u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizard.UpdatePerformanceLevel from {0} to {1}.", local.PerformanceLevel.ToString(), perfLevel.ToString());
			RunIgnoreSPUpdatedConcurrencyException("SearchConfigWizard.UpdatePerformanceLevel", delegate
			{
				SearchService local2 = SearchService.Local;
				if (local2 == null)
				{
					ArgumentNullException ex2 = new ArgumentNullException("SearchService.Local");
					ULS.SendExceptionTag(1684746599u, ULSCat.msoulscat_SEARCH_Admin, ex2, "SearchConfigWizard.UpdatePerformanceLevel finds a null SearchService.Local.");
					throw ex2;
				}
				local2.PerformanceLevel = perfLevel;
				local2.Update();
			});
		}
		else
		{
			ULS.SendTraceTag(1684746600u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "SearchConfigWizard.UpdatePerformanceLevel ignore. Perf level is {0}", local.PerformanceLevel.ToString());
		}
	}

	internal override Microsoft.Office.Server.Search.Administration.AbstractSearchConfigWizard GetFarmSearchConfigWizard()
	{
		return FarmSearchConfigWizard;
	}

	private void UpdateExtendedQueryProperties(bool newSSA)
	{
		if (SearchQueryServiceLocations != null)
		{
			searchApplication.Properties[FastServiceApplicationProperties.FASTSearchQueryServiceLocation.ToString()] = SearchQueryServiceLocations;
		}
		if (SearchAdminServiceLocation != null)
		{
			searchApplication.Properties[FastServiceApplicationProperties.FASTSearchAdminServiceLocation.ToString()] = SearchAdminServiceLocation;
		}
		if (SearchResourceStoreLocation != null)
		{
			searchApplication.Properties[FastServiceApplicationProperties.FASTSearchResourceStoreLocation.ToString()] = SearchResourceStoreLocation;
		}
		if (SearchAdminServiceAuthentication != null)
		{
			searchApplication.Properties[FastServiceApplicationProperties.FASTSearchAdminServiceAuthenticationUser.ToString()] = SearchAdminServiceAuthentication;
		}
		if (newSSA)
		{
			searchApplication.DefaultSearchProvider = SearchProvider.FASTSearch;
			searchApplication.Properties[FastServiceApplicationProperties.FASTSearchManagedPropertyResultMapping.ToString()] = "N/A";
		}
	}

	private void CreateFastSearchApp()
	{
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.UpdateIgnoreSPUpdatedConcurrencyException("SearchConfigWizard.CreateSearchApp() searchapp Update.", delegate
		{
			searchApplication.Update(ensure: true);
		}, delegate
		{
			searchApplication = searchApplication.Clone() as SearchServiceApplication;
		});
	}

	private void CreateSearchApp()
	{
		try
		{
			string newSSAName = FarmSearchConfigWizard.NewSSAName;
			bool newSSACloudIndex = FarmSearchConfigWizard.NewSSACloudIndex;
			searchApplication = SearchService.Service.SearchApplications.GetValue<SearchServiceApplication>(newSSAName);
			if (searchApplication == null)
			{
				searchApplication = SearchService.Service.CreateApplicationWithDefaultTopology(newSSAName, newSSACloudIndex, SearchManagerWebServiceApplicationPool, SearchAdminWebServiceApplicationPool);
				if (searchApplication == null)
				{
					ULS.SendTraceTag(1684746607u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizard.CreateSearchApp() failed. SearchService.Service.CreateApplicationWithDefaultTopology returns null.");
					throw new ArgumentNullException("searchApplication");
				}
				ULS.SendTraceTag(1684746608u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "SearchConfigWizard.CreateSearchApp() created new SearchApplication with Id {0}.", searchApplication.Id);
				if (Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsMOSSEnterpriseSKU())
				{
					CreateFastSearchApp();
				}
				Microsoft.Office.Server.Search.Administration.SearchAdminUtils.UpdateIgnoreSPUpdatedConcurrencyException("SearchConfigWizard.CreateSearchApp() searchapp provision.", delegate
				{
					searchApplication.Provision();
				}, delegate
				{
					searchApplication = searchApplication.Clone() as SearchServiceApplication;
				});
			}
			SearchServiceApplicationProxy newProxy = null;
			newProxy = SearchService.Service.CreateProxy(newSSAName, searchApplication, SPPartitionOptions.UnPartitioned);
			newProxy.Update();
			Microsoft.Office.Server.Search.Administration.SearchAdminUtils.UpdateIgnoreSPUpdatedConcurrencyException("SearchConfigWizard.CreateSearchApp() newProxy provision.", delegate
			{
				newProxy.Provision();
			}, delegate
			{
				newProxy = newProxy.Clone() as SearchServiceApplicationProxy;
			});
			SPServiceApplicationProxyGroup sPServiceApplicationProxyGroup = SPServiceApplicationProxyGroup.Default;
			SearchServiceApplicationProxy searchServiceApplicationProxy = null;
			foreach (SPServiceApplicationProxy proxy in sPServiceApplicationProxyGroup.Proxies)
			{
				if (proxy.GetType() == typeof(SearchServiceApplicationProxy))
				{
					searchServiceApplicationProxy = proxy as SearchServiceApplicationProxy;
					if (searchServiceApplicationProxy != null)
					{
						break;
					}
				}
			}
			if (searchServiceApplicationProxy == null)
			{
				sPServiceApplicationProxyGroup.Add(newProxy);
				sPServiceApplicationProxyGroup.Update();
			}
			ClearTopologySettings();
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1684746609u, ULSCat.msoulscat_SEARCH_Admin, ex, "CreateSearchApp failed with exception.");
			if (searchApplication != null)
			{
				try
				{
					SearchServiceProxy value = searchApplication.Farm.ServiceProxies.GetValue<SearchServiceProxy>();
					ULS.SendTraceTag(1684746610u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Get proxy for current SSA.");
					if (value != null)
					{
						ULS.SendTraceTag(1684746611u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Proxy is NOT null.");
						foreach (SearchServiceApplicationProxy applicationProxy in value.ApplicationProxies)
						{
							ULS.SendTraceTag(1684746612u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Delete proxyApps.");
							if (applicationProxy != null && searchApplication.IsConnected(applicationProxy))
							{
								applicationProxy.Delete();
							}
						}
					}
					RefreshSSA();
					searchApplication.Unprovision(deleteData: true);
					searchApplication.Delete();
				}
				catch (Exception ex2)
				{
					ULS.SendExceptionTag(1684746613u, ULSCat.msoulscat_SEARCH_Admin, ex2, "Clearing SSA threw an exception. Ignore it.");
				}
				finally
				{
					ULS.SendTraceTag(1684746614u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Monitorable, "Removing the new created SSA.");
					searchApplication = null;
				}
				ULS.SendTraceTag(1684746615u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Monitorable, "Removed the new created SSA.");
			}
			throw;
		}
	}

	private void RefreshSSA()
	{
		if (searchApplication == null)
		{
			throw new ArgumentNullException("searchApplication");
		}
		searchApplication = (SearchServiceApplication)searchApplication.Clone();
	}

	private void UpdateSSAAccount(bool isNewCreatedSearchApp)
	{
		RefreshSSA();
		Microsoft.Office.Server.Search.Administration.SearchConfigWizard scw = (isNewCreatedSearchApp ? FarmSearchConfigWizard : this);
		ULS.SendTraceTag(1684746617u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "Sets SSA account: {0}.", scw.ApplicationAccountUsername);
		_ = searchApplication.Name;
		RunIgnoreSPUpdatedConcurrencyException("UpdateSSAAccount", delegate
		{
			searchApplication = (SearchServiceApplication)searchApplication.Clone();
			SPCentralAdministrationSecurity administrationAccessControl = searchApplication.GetAdministrationAccessControl();
			SecurityIdentifier securityIdentifier = (SecurityIdentifier)new NTAccount(scw.ApplicationAccountUsername).Translate(typeof(SecurityIdentifier));
			administrationAccessControl.SetAccessRule(new SPAclAccessRule<SPCentralAdministrationRights>(new SecurityIdentifier(securityIdentifier.Value), SPCentralAdministrationRights.FullControl));
			searchApplication.SetAdministrationAccessControl(administrationAccessControl);
		});
	}

	private void UpdateSearchApp()
	{
		if (searchApplication == null)
		{
			throw new ArgumentNullException("searchApplication");
		}
		if (searchApplication.Status == SPObjectStatus.Provisioning)
		{
			searchApplication.Provision();
		}
		TopologySettings topologySettings = new TopologySettings(searchApplication);
		if (string.Equals(topologySettings.ToXml(TopologySettingsXmlOptions.None), GetTopologySettings().ToXml(TopologySettingsXmlOptions.None), StringComparison.InvariantCultureIgnoreCase))
		{
			ULS.SendTraceTag(1684746803u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Nothing changed with topology. Return from UpdateSearchApp.");
			return;
		}
		Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus statusObject = Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus.GetStatusObject(searchApplication);
		TopologySettings topologySettings2 = GetTopologySettings();
		string text = topologySettings2.ToXml(TopologySettingsXmlOptions.None);
		ULS.SendTraceTag(1684746804u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "topologySettingsToUpdate's xml of TopologySettingsXmlOptions.None is {0}.", text);
		ULS.SendTraceTag(1684746805u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "topologySettingsToUpdate's xml of TopologySettingsXmlOptions.WriteComponentIds is {0}.", topologySettings2.ToXml(TopologySettingsXmlOptions.WriteComponentIds));
		switch (statusObject.State)
		{
		case Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.Inactive:
		case Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.Failed:
		case Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.Canceled:
		case Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.FailedCancel:
			Microsoft.Office.Server.Search.Administration.TopologyCommitJobDefinition.Create(searchApplication, topologySettings2);
			break;
		case Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.Finished:
			if (!string.Equals(statusObject.TopologySettingsXml, text, StringComparison.InvariantCulture))
			{
				Microsoft.Office.Server.Search.Administration.TopologyCommitJobDefinition.Create(searchApplication, topologySettings2);
			}
			break;
		default:
		{
			NotSupportedException ex = new NotSupportedException();
			ULS.SendExceptionTag(1684746806u, ULSCat.msoulscat_SEARCH_Admin, ex, "SearchConfigWizard.UpdateSearchApp() failed not supporting {0}.", statusObject.State.ToString());
			throw ex;
		}
		}
		WaitForTopologyTimerJobToFinish();
		StopUnusedSearchServiceInstances();
	}

	private void WaitForTopologyTimerJobToFinish()
	{
		Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus currentState;
		while (true)
		{
			currentState = Microsoft.Office.Server.Search.Administration.TopologyCommitJobStatus.GetStatusObject(searchApplication);
			if (currentState.State == Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.Finished)
			{
				return;
			}
			if (!Microsoft.Office.Server.Search.Administration.SearchAdminUtils.IsNullOrEmptyString(currentState.FailureMessage))
			{
				ULS.SendTraceTag(1684746807u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Topology Timer job has failure message: {0}; but still in stage: {1}.", currentState.FailureMessage, currentState.State.ToString());
			}
			if (currentState.State == Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.Canceled)
			{
				ULS.SendTraceTag(1684746808u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Topology Timer job was cancelled for SearchServiceApplication Id: {0}.", searchApplication.Id);
				UpdateIgnoreSPUpdatedConcurrencyException("Update ProvisioningSSAFailureMessage: " + currentState.FailureMessage, delegate
				{
					ProvisioningSSAFailureMessage = currentState.FailureMessage;
				});
				throw new SearchConfigWizardException(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizardFinish_TopologyTimerJobCancelled), new object[1] { currentState.FailureMessage }));
			}
			if (currentState.State == Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.Failed || currentState.State == Microsoft.Office.Server.Search.Administration.TopologyCommitJobState.FailedCancel)
			{
				break;
			}
			Thread.Sleep(1000);
		}
		ULS.SendTraceTag(1684746809u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Topology Timer job failed for SearchServiceApplication Id: {0}.", searchApplication.Id);
		UpdateIgnoreSPUpdatedConcurrencyException("Update ProvisioningSSAFailureMessage:" + currentState.FailureMessage, delegate
		{
			ProvisioningSSAFailureMessage = currentState.FailureMessage;
		});
		throw new SearchConfigWizardException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizardFinish_TopologyTimerJobFailed) + currentState.FailureMessage);
	}

	private void Update()
	{
		SCWContext.Update();
	}
}
