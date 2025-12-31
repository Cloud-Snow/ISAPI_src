using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Ceres.AnalysisEngine.Shared;
using Microsoft.Ceres.AnalysisEngine.Shared.Services;
using Microsoft.Ceres.Common.Utils.Net;
using Microsoft.Ceres.CoreServices.Tools.Management.Client;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Analytics;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Administration;

/// <summary>Provides an entry point to adjust the settings used for query-independent rank computation for calculating the relevance of Enterprise Search results.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class Ranking : RankingManager
{
	private RankingFilter rankingFilter;

	internal SearchServiceApplication parent;

	private SearchObjectOwner owner;

	internal Microsoft.Office.Server.Search.Administration.CrcComputation crcComputation;

	private RankParamCollection rankingParameters;

	private DateTime lastRankingUpdateStart;

	private DateTime lastRankingUpdateEnd;

	private DateTime lastRefresh;

	private AnalysisState analysisState;

	private int analysisProgress;

	private static readonly TimeSpan GauranteedFreshInterval = new TimeSpan(0, 0, 2);

	private SqlSession sqlSessionConfig;

	private readonly string AnalysisName = "SearchAnalytics";

	private readonly string AnalysisConfigIncrementalDBDumpKey = "IncrementalDBDump";

	private readonly string AnalysisConfigInputFlowChunksKey = "InputFlowChunks";

	private Microsoft.Office.Server.Search.Administration.RankingDatabase database;

	private Microsoft.Office.Server.Search.Administration.LanguageResourcesDatabase languageDatabase;

	private static Microsoft.Office.Server.Search.Administration.CrcInitializer s_crcInit = new Microsoft.Office.Server.Search.Administration.CrcInitializer();

	internal static Microsoft.Office.Server.Search.Administration.CrcInitializer CrcInit => s_crcInit;

	internal Microsoft.Office.Server.Search.Administration.RankingDatabase Database
	{
		get
		{
			if (database == null)
			{
				database = new Microsoft.Office.Server.Search.Administration.RankingDatabase(parent);
			}
			return database;
		}
	}

	internal Microsoft.Office.Server.Search.Administration.LanguageResourcesDatabase LanguageDatabase
	{
		get
		{
			if (languageDatabase == null)
			{
				languageDatabase = new Microsoft.Office.Server.Search.Administration.LanguageResourcesDatabase(parent);
			}
			return languageDatabase;
		}
	}

	internal SearchServiceApplication SearchApplication => parent;

	internal SqlSession SqlConfig
	{
		get
		{
			if (sqlSessionConfig == null)
			{
				sqlSessionConfig = new SqlSession(parent.SearchSettingsDatabaseConnectionString);
			}
			return sqlSessionConfig;
		}
	}

	internal override SearchObjectOwner Owner => owner;

	internal override ISearchServiceApplication Ssa => parent;

	public Guid TenantId => owner.SPSiteSubscriptionId;

	/// <summary>Gets the collection of ranking parameters for the search service of a Shared Services Provider.</summary>
	/// <returns>A <see cref="T:Microsoft.Office.Server.Search.Administration.RankParamCollection" /> object representing the collection of ranking parameters.</returns>
	[Obsolete]
	public RankParamCollection RankingParameters
	{
		get
		{
			if (owner.Level != SearchObjectLevel.Ssa)
			{
				throw new UnauthorizedAccessException();
			}
			if (rankingParameters == null)
			{
				rankingParameters = new RankParamCollection(this);
			}
			return rankingParameters;
		}
	}

	/// <summary>Gets the time when the last ranking update started.</summary>
	/// <returns>A System.DateTime object that represents the date and time value when the last ranking update started.</returns>
	public DateTime LastUpdateStart
	{
		get
		{
			if (owner.Level < SearchObjectLevel.SPSiteSubscription)
			{
				throw new UnauthorizedAccessException();
			}
			RefreshAnalysisStatusIfNeeded();
			return lastRankingUpdateStart;
		}
	}

	/// <summary>Gets the time when the last ranking update completed.</summary>
	/// <returns>A System.DateTime object that represents the date and time value when the last ranking update completed.</returns>
	public DateTime LastUpdateEnd
	{
		get
		{
			if (owner.Level < SearchObjectLevel.SPSiteSubscription)
			{
				throw new UnauthorizedAccessException();
			}
			RefreshAnalysisStatusIfNeeded();
			return lastRankingUpdateEnd;
		}
	}

	/// <summary>Gets information about the ranking update status.</summary>
	/// <returns>A value from the <see cref="T:Microsoft.Office.Server.Search.Administration.RankingUpdateStatus" /> enumeration describing the ranking update status.</returns>
	public AnalysisState Status
	{
		get
		{
			if (owner.Level < SearchObjectLevel.SPSiteSubscription)
			{
				throw new UnauthorizedAccessException();
			}
			RefreshAnalysisStatusIfNeeded();
			return analysisState;
		}
	}

	public int Progress
	{
		get
		{
			if (owner.Level < SearchObjectLevel.SPSiteSubscription)
			{
				throw new UnauthorizedAccessException();
			}
			RefreshAnalysisStatusIfNeeded();
			return analysisProgress;
		}
	}

	public override bool QuerySuggestionsEnabled
	{
		get
		{
			if (owner.Level < SearchObjectLevel.Ssa)
			{
				throw new UnauthorizedAccessException();
			}
			Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(SearchApplication, owner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
			return parent.QuerySuggestionsEnabled;
		}
		set
		{
			if (owner.Level < SearchObjectLevel.Ssa)
			{
				throw new UnauthorizedAccessException();
			}
			Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(SearchApplication, owner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
			parent.QuerySuggestionsEnabled = value;
			parent.Update();
		}
	}

	private void Initialize(SearchServiceApplication searchApplication, RankingFilter rankingFilter, SearchObjectOwner owner)
	{
		Microsoft.Office.Server.Search.Administration.SearchAdminUtils.ThrowIfConnectorSearchApplication(searchApplication);
		parent = searchApplication;
		this.owner = owner;
		crcComputation = new Microsoft.Office.Server.Search.Administration.CrcComputation();
		crcComputation.InitInternalTables();
		lastRefresh = DateTime.MinValue;
		this.rankingFilter = rankingFilter;
	}

	private void RefreshAnalysisStatusIfNeeded()
	{
		if ((DateTime.Now - lastRefresh).CompareTo(GauranteedFreshInterval) > 0)
		{
			RefreshAnalysisStatus();
		}
	}

	private void RefreshAnalysisStatus()
	{
		try
		{
			using SystemClient systemClient = parent.GetSystemClient();
			IAnalysisEngineAgent managementAgentClient = systemClient.GetManagementAgentClient<IAnalysisEngineAgent>(systemClient.NodeName, "AnalysisEngineComponent");
			AnalysisInfo analysis = managementAgentClient.GetAnalysis(AnalysisName);
			analysisState = analysis.State;
			lastRefresh = DateTime.Now;
			lastRankingUpdateStart = analysis.LastRunCompletedStartTime ?? DateTime.MinValue;
			lastRankingUpdateEnd = analysis.LastRunCompletedTime ?? DateTime.MinValue;
			analysisProgress = analysis.Progress;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(2209439u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "Exception getting analytics progress: {0}", ex.Message);
		}
	}

	internal Ranking(SearchServiceApplication searchApplication, RankingFilter rankingFilter, SearchObjectOwner owner)
	{
		if (searchApplication == null)
		{
			throw new ArgumentNullException("searchApplication");
		}
		Initialize(searchApplication, rankingFilter, owner);
	}

	internal override void AddAuthorityPage(string urlNormalized, int level)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(SearchApplication, owner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		urlNormalized = UrlNormalizationUtils.NormalizeUrl(urlNormalized);
		uint num = crcComputation.Crc32(urlNormalized);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_AddAuthorityPage");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int);
		sqlCommand.Parameters["@ReturnValue"].Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@TenantId", SqlDbType.UniqueIdentifier).Value = owner.SPSiteSubscriptionId;
		sqlCommand.Parameters.Add("@Url", SqlDbType.NVarChar).Value = urlNormalized;
		sqlCommand.Parameters.Add("@Hash", SqlDbType.Int).Value = (int)num;
		sqlCommand.Parameters.Add("@AuthorityLevel", SqlDbType.Int).Value = level;
		SqlConfig.ExecuteNonQuery(sqlCommand);
		if ((int)sqlCommand.Parameters["@ReturnValue"].Value == 547)
		{
			throw new ArgumentException(CreateDuplicateAuthorityPageExceptionMessage(urlNormalized));
		}
	}

	internal static string CreateDuplicateAuthorityPageExceptionMessage(string urlNormalized)
	{
		return string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Ranking_DuplicateAuthorityPage), new object[1] { urlNormalized });
	}

	internal override void UpdateAuthorityPageUrl(string oldUrlNormalized, string newUrlNormalized)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(SearchApplication, owner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		oldUrlNormalized = UrlNormalizationUtils.NormalizeUrl(oldUrlNormalized);
		newUrlNormalized = UrlNormalizationUtils.NormalizeUrl(newUrlNormalized);
		uint num = crcComputation.Crc32(newUrlNormalized);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_UpdateAuthorityPageUrl");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@TenantId", SqlDbType.UniqueIdentifier).Value = owner.SPSiteSubscriptionId;
		sqlCommand.Parameters.Add("@OldUrl", SqlDbType.NVarChar).Value = oldUrlNormalized;
		sqlCommand.Parameters.Add("@NewUrl", SqlDbType.NVarChar).Value = newUrlNormalized;
		sqlCommand.Parameters.Add("@NewHash", SqlDbType.Int).Value = (int)num;
		SqlConfig.ExecuteNonQuery(sqlCommand);
	}

	internal override void DeleteAuthorityPage(string url)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(SearchApplication, owner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		url = UrlNormalizationUtils.NormalizeUrl(url);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_DeleteAuthorityPage");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@TenantId", SqlDbType.UniqueIdentifier).Value = owner.SPSiteSubscriptionId;
		sqlCommand.Parameters.Add("@Url", SqlDbType.NVarChar).Value = url;
		SqlConfig.ExecuteNonQuery(sqlCommand);
	}

	internal void UpdateRankingParameter(string strParamName, float fParamValue)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(SearchApplication, owner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_SetSchemaParameter");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ParamName", SqlDbType.NVarChar).Value = strParamName;
		sqlCommand.Parameters.Add("@IsString", SqlDbType.Bit).Value = false;
		sqlCommand.Parameters.Add("@strValue", SqlDbType.NVarChar).Value = string.Empty;
		sqlCommand.Parameters.Add("fltValue", SqlDbType.Float).Value = fParamValue;
		SqlConfig.ExecuteNonQuery(sqlCommand);
	}

	private AuthorityPage CreateAuthorityPageFromRow(SqlDataReader reader)
	{
		string urlString = (string)reader["DisplayURL"];
		float level = 0.01f * (float)(int)reader["AuthorityLevel"];
		return new AuthorityPage(authorityPages, urlString, level);
	}

	internal override List<AuthorityPage> GetAuthorityPages()
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(SearchApplication, owner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		List<AuthorityPage> list = new List<AuthorityPage>();
		SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetAuthorityPages");
		sqlCommand.Parameters.Add("@TenantId", SqlDbType.UniqueIdentifier).Value = owner.SPSiteSubscriptionId;
		sqlCommand.CommandType = CommandType.StoredProcedure;
		SqlDataReader sqlDataReader = SqlConfig.ExecuteReader(sqlCommand);
		try
		{
			while (sqlDataReader.Read())
			{
				AuthorityPage item = CreateAuthorityPageFromRow(sqlDataReader);
				list.Add(item);
			}
			return list;
		}
		finally
		{
			sqlDataReader.Close();
		}
	}

	private DemotedSite CreateDemotedSiteFromRow(SqlDataReader reader)
	{
		string url = (string)reader["DisplayURL"];
		return new DemotedSite(url, demotedSites);
	}

	internal override List<DemotedSite> GetDemotedSites()
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(SearchApplication, owner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		List<DemotedSite> list = new List<DemotedSite>();
		SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetDemotedSites");
		sqlCommand.Parameters.Add("@TenantId", SqlDbType.UniqueIdentifier).Value = owner.SPSiteSubscriptionId;
		sqlCommand.CommandType = CommandType.StoredProcedure;
		SqlDataReader sqlDataReader = SqlConfig.ExecuteReader(sqlCommand);
		try
		{
			while (sqlDataReader.Read())
			{
				DemotedSite item = CreateDemotedSiteFromRow(sqlDataReader);
				list.Add(item);
			}
			return list;
		}
		finally
		{
			sqlDataReader.Close();
		}
	}

	internal override void AddDemotedSite(string urlNormalized)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(SearchApplication, owner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		urlNormalized = UrlNormalizationUtils.NormalizeUrl(urlNormalized);
		uint num = crcComputation.Crc32(urlNormalized);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_AddDemotedSite");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int);
		sqlCommand.Parameters["@ReturnValue"].Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@TenantId", SqlDbType.UniqueIdentifier).Value = owner.SPSiteSubscriptionId;
		sqlCommand.Parameters.Add("@Url", SqlDbType.NVarChar).Value = urlNormalized;
		sqlCommand.Parameters.Add("@Hash", SqlDbType.Int).Value = (int)num;
		SqlConfig.ExecuteNonQuery(sqlCommand);
		if ((int)sqlCommand.Parameters["@ReturnValue"].Value == 547)
		{
			throw new ArgumentException(CreateDuplicateDemotedSiteExceptionMessage(urlNormalized));
		}
	}

	internal static string CreateDuplicateDemotedSiteExceptionMessage(string urlNormalized)
	{
		return string.Format(CultureInfo.CurrentCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Ranking_DuplicateDemotedSite), new object[1] { urlNormalized });
	}

	internal override void DeleteDemotedSite(string url)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(SearchApplication, owner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		url = UrlNormalizationUtils.NormalizeUrl(url);
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_DeleteDemotedSite");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@TenantId", SqlDbType.UniqueIdentifier).Value = owner.SPSiteSubscriptionId;
		sqlCommand.Parameters.Add("@Url", SqlDbType.NVarChar).Value = url;
		SqlConfig.ExecuteNonQuery(sqlCommand);
	}

	internal override List<int> GetLanguageResources()
	{
		if (rankingFilter == RankingFilter.Administration)
		{
			Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(SearchApplication, owner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		}
		return LanguageDatabase.GetLanguageResources(this);
	}

	internal override List<LanguageResourcePhrase> GetLanguagePhrases(LanguageResourceType type, CultureInfo culture)
	{
		if (rankingFilter == RankingFilter.Administration)
		{
			Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(SearchApplication, owner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		}
		return LanguageDatabase.GetLanguagePhrases(this, type, culture, rankingFilter);
	}

	internal override void AddLanguageResourcePhrase(LanguageResourcePhrase languageResourcePhrase)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(SearchApplication, owner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		LanguageDatabase.AddLanguageResourcePhrase(languageResourcePhrase);
	}

	internal override void RemoveLanguageResourcePhrase(LanguageResourcePhrase languageResourcePhrase)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(SearchApplication, owner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		LanguageDatabase.RemoveLanguageResourcePhrase(languageResourcePhrase);
	}

	internal override string GetSearchApplicationName()
	{
		return parent.GetSearchApplicationName();
	}

	internal override List<RankingModel> GetRankingModels()
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(SearchApplication, owner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		return Database.GetRankingModels(this, rankingFilter);
	}

	internal override void AddRankingModel(RankingModel model)
	{
		if (rankingFilter != RankingFilter.Administration)
		{
			throw new UnauthorizedAccessException();
		}
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(SearchApplication, owner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		Database.AddRankingModel(this, model, SearchApplication.MaxRankingModels);
	}

	internal override void RemoveRankingModel(RankingModel model)
	{
		if (rankingFilter != RankingFilter.Administration)
		{
			throw new UnauthorizedAccessException();
		}
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(SearchApplication, owner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		Database.RemoveRankingModel(this, model);
	}

	internal override void UpdateRankingModel(RankingModel model)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(SearchApplication, owner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		Database.UpdateRankingModel(this, model);
	}

	internal override void MakeDefault(RankingModel model)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(SearchApplication, owner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		Database.SetDefaultRankingModel(this, model);
	}

	internal void RemoveRelevanceSettingsForTenant(Guid tenantId)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(SearchApplication, owner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		Database.RemoveRelevanceSettingsForTenant(tenantId);
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.Search.Administration.Ranking" /> class.</summary>
	/// <param name="searchContext">A <see cref="T:Microsoft.Office.Server.Search.Administration.SearchContext" /> object representing a Shared Services Provider's search service.</param>
	[Obsolete("This constructor is deprecated now.")]
	public Ranking(SearchContext searchContext)
	{
		if (searchContext == null || searchContext.SearchApplication == null)
		{
			throw new ArgumentNullException("searchContext");
		}
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(searchContext.SearchApplication, SearchObjectLevel.Ssa, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		SearchObjectOwner searchObjectOwner = new SearchObjectOwner(Guid.Empty, Guid.Empty, Guid.Empty, Guid.Empty);
		Initialize(searchContext.SearchApplication, RankingFilter.Administration, searchObjectOwner);
	}

	public Ranking(SearchServiceApplication searchApplication, SearchObjectOwner owner)
	{
		if (owner == null)
		{
			throw new ArgumentNullException("owner");
		}
		Initialize(searchApplication, RankingFilter.Administration, owner);
	}

	/// <summary>Starts a ranking update.</summary>
	/// <param name="type">A value from the <see cref="T:Microsoft.Office.Server.Search.Administration.RankingUpdateType" /> enumeration specifying the ranking update type.</param>
	public void StartRankingUpdate(RankingUpdateType type)
	{
		if (owner.Level < SearchObjectLevel.SPSiteSubscription)
		{
			throw new UnauthorizedAccessException();
		}
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(SearchApplication, owner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		using SystemClient systemClient = parent.GetSystemClient();
		IAnalysisEngineAgent managementAgentClient = systemClient.GetManagementAgentClient<IAnalysisEngineAgent>(systemClient.NodeName, "AnalysisEngineComponent");
		AnalysisState state = managementAgentClient.GetAnalysis(AnalysisName).State;
		if (state == AnalysisState.Stopped || state == AnalysisState.Failed)
		{
			bool flag = true;
			if (type == RankingUpdateType.FullUpdate)
			{
				managementAgentClient.ClearAnalysis(AnalysisName);
				flag = false;
			}
			Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi searchAnalyticsApi = new Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi(parent);
			searchAnalyticsApi.IncrementIncrementalTimestamps();
			Dictionary<string, string> analysisConfiguration = managementAgentClient.GetAnalysisConfiguration(AnalysisName);
			analysisConfiguration[AnalysisConfigIncrementalDBDumpKey] = flag.ToString(CultureInfo.InvariantCulture);
			analysisConfiguration[AnalysisConfigInputFlowChunksKey] = "1";
			managementAgentClient.SetAnalysisConfiguration(AnalysisName, analysisConfiguration);
			managementAgentClient.StartAnalysis(AnalysisName);
			return;
		}
		throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Ranking_InvalidAnalyticsState));
	}

	public void StopRankingUpdate()
	{
		if (owner.Level < SearchObjectLevel.SPSiteSubscription)
		{
			throw new UnauthorizedAccessException();
		}
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(SearchApplication, owner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		using SystemClient systemClient = parent.GetSystemClient();
		IAnalysisEngineAgent managementAgentClient = systemClient.GetManagementAgentClient<IAnalysisEngineAgent>(systemClient.NodeName, "AnalysisEngineComponent");
		AnalysisState state = managementAgentClient.GetAnalysis(AnalysisName).State;
		if (state != AnalysisState.Stopped || (state != AnalysisState.Stopping && state != AnalysisState.Failed))
		{
			Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi searchAnalyticsApi = new Microsoft.Office.Server.Search.Analytics.SearchAnalyticsApi(parent);
			searchAnalyticsApi.IncrementIncrementalTimestamps();
			managementAgentClient.StopAnalysis(AnalysisName);
			return;
		}
		throw new InvalidOperationException(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Ranking_InvalidAnalyticsState));
	}

	public override List<string> GetQuerySuggestionCandidates(Guid sourceId)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(SearchApplication, owner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetQuerySuggestionCandidates");
		sqlCommand.Parameters.Add("@TenantId", SqlDbType.UniqueIdentifier).Value = owner.SPSiteSubscriptionId;
		sqlCommand.Parameters.Add("@SiteId", SqlDbType.UniqueIdentifier).Value = owner.SPSiteId;
		sqlCommand.Parameters.Add("@WebId", SqlDbType.UniqueIdentifier).Value = owner.SPWebId;
		sqlCommand.Parameters.Add("@SourceId", SqlDbType.UniqueIdentifier).Value = sourceId;
		sqlCommand.CommandType = CommandType.StoredProcedure;
		SqlDataReader sqlDataReader = SqlConfig.ExecuteReader(sqlCommand);
		List<string> list = new List<string>();
		try
		{
			while (sqlDataReader.Read())
			{
				list.Add((string)sqlDataReader[0]);
			}
			return list;
		}
		finally
		{
			sqlDataReader.Close();
		}
	}
}
