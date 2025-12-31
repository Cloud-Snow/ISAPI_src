using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Text;
using Microsoft.Ceres.Common.Utils.Net;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Administration.Utilities;

namespace Microsoft.Office.Server.Search.RankerTuning;

internal sealed class RankingTuner
{
	private SearchServiceApplication parent;

	private SearchObjectOwner owner;

	private SqlSession sqlSession;

	private string allManagedPropertiesKey;

	private static int cacheSize = 100;

	private static long cacheLifetime = 1800000L;

	private static Microsoft.Office.Server.Search.RankerTuning.Cache<string, Dictionary<string, ManagedPropertyInfo>> managedPropertyCache = new Microsoft.Office.Server.Search.RankerTuning.Cache<string, Dictionary<string, ManagedPropertyInfo>>(cacheSize, cacheLifetime);

	internal SqlSession SettingsDBSqlSession
	{
		get
		{
			if (sqlSession == null)
			{
				sqlSession = new SqlSession(parent.SearchSettingsDatabaseConnectionString);
			}
			return sqlSession;
		}
	}

	private void Initialize(SearchServiceApplication searchApplication, SearchObjectOwner searchObjectOwner)
	{
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker.CheckParentFarmRights(searchApplication, searchObjectOwner.Level, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage, throwException: true);
		parent = searchApplication;
		owner = searchObjectOwner;
		allManagedPropertiesKey = string.Concat(owner.SPSiteSubscriptionId, "@", owner.SPSiteId);
	}

	private RankingModel GetRankingModel(Guid ModelId)
	{
		List<RankingModel> allRankingModels = GetAllRankingModels(includeDrafts: true);
		RankingModel rankingModel = allRankingModels.Find((RankingModel x) => x.ID == ModelId);
		if (rankingModel == null)
		{
			return null;
		}
		rankingModel.rankingManager = new Ranking(parent, owner);
		return rankingModel;
	}

	private void CopyTRMProperties(Guid sourceModel, Guid targetModel, Guid lastSavedModelId, string targetModelName)
	{
		TunableRankingModel tunableModelDetails = GetTunableModelDetails(sourceModel);
		StringBuilder stringBuilder = new StringBuilder();
		StringBuilder stringBuilder2 = new StringBuilder();
		for (int i = 0; i < tunableModelDetails.StaticFeaturesToTune.Length; i++)
		{
			if (stringBuilder.Length > 0)
			{
				stringBuilder.Append(TunableRankingModel.SemiColon);
			}
			stringBuilder.Append(tunableModelDetails.StaticFeaturesToTune[i]);
		}
		for (int j = 0; j < tunableModelDetails.DynamicFeaturesToTune.Length; j++)
		{
			if (stringBuilder2.Length > 0)
			{
				stringBuilder2.Append(TunableRankingModel.SemiColon);
			}
			stringBuilder2.Append(tunableModelDetails.DynamicFeaturesToTune[j]);
		}
		SetTunableModelDetails(new TunableRankingModel(targetModel, targetModelName, IsBuiltIn: false, tunableModelDetails.IsBuiltIn ? sourceModel : tunableModelDetails.BaseModelId, DateTime.UtcNow, lastSavedModelId, tunableModelDetails.SourceId, stringBuilder.ToString(), stringBuilder2.ToString(), -1));
	}

	private string GetDescriptionForTRM(string currentDesciption)
	{
		if (!string.IsNullOrEmpty(currentDesciption))
		{
			return "Created through the tuning tool";
		}
		return $"Created through the tuning tool: Original desciption={currentDesciption}";
	}

	private Dictionary<string, ManagedPropertyInfo> GetAllManagedProperties()
	{
		Microsoft.Office.Server.Search.Administration.Utilities.CacheEntry<string, Dictionary<string, ManagedPropertyInfo>> cacheEntry = managedPropertyCache.Get(allManagedPropertiesKey, DateTime.Now.Ticks / 10000);
		if (cacheEntry != null)
		{
			return cacheEntry.Value;
		}
		Microsoft.Office.Server.Search.Administration.SchemaManager schemaManager = new Microsoft.Office.Server.Search.Administration.SchemaManager(parent, new Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker(), owner);
		Dictionary<string, ManagedPropertyInfo> dictionary = new Dictionary<string, ManagedPropertyInfo>();
		foreach (ManagedPropertyInfo item in schemaManager.GetManagedPropertiesInternal())
		{
			dictionary.Add(item.Name, item);
		}
		managedPropertyCache.Update(allManagedPropertiesKey, dictionary, DateTime.Now.Ticks / 10000);
		return dictionary;
	}

	private SqlCommand SProcCommandWithOwnerParameters(string sprocName)
	{
		SqlCommand sqlCommand = new SqlCommand(sprocName);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@TenantId", SqlDbType.UniqueIdentifier).Value = owner.SPSiteSubscriptionId;
		sqlCommand.Parameters.Add("@SiteId", SqlDbType.UniqueIdentifier).Value = owner.SPSiteId;
		sqlCommand.Parameters.Add("@WebId", SqlDbType.UniqueIdentifier).Value = owner.SPWebId;
		sqlCommand.Parameters.Add("@FarmId", SqlDbType.UniqueIdentifier).Value = owner.SPFarmId;
		return sqlCommand;
	}

	private List<ManagedPropertyInfo> ApplyContextBasedShortlisting(List<ManagedPropertyInfo> allTextManagedProperties)
	{
		int count = allTextManagedProperties.Count;
		Dictionary<string, List<int>> dictionary = new Dictionary<string, List<int>>();
		Dictionary<string, List<int>> dictionary2 = new Dictionary<string, List<int>>();
		int num = 0;
		foreach (ManagedPropertyInfo allTextManagedProperty in allTextManagedProperties)
		{
			if (allTextManagedProperty.Pid != 0 && allTextManagedProperty.Context != 0)
			{
				string key = (string.IsNullOrEmpty(allTextManagedProperty.FullTextIndex) ? "DefaultIdx" : allTextManagedProperty.FullTextIndex);
				if (!dictionary.ContainsKey(key))
				{
					dictionary.Add(key, new List<int>());
					dictionary2.Add(key, new List<int>());
				}
				dictionary[key].Add(allTextManagedProperty.Context);
				dictionary2[key].Add(allTextManagedProperty.Pid);
				num++;
			}
		}
		HashSet<int> hashSet = new HashSet<int>();
		foreach (KeyValuePair<string, List<int>> item in dictionary)
		{
			HashSet<int> hashSet2 = new HashSet<int>();
			count = item.Value.Count;
			int[] array = item.Value.ToArray();
			int[] array2 = dictionary2[item.Key].ToArray();
			Array.Sort(array2, array);
			for (num = 0; num < count; num++)
			{
				if (!hashSet2.Contains(array[num]))
				{
					hashSet2.Add(array[num]);
					hashSet.Add(array2[num]);
				}
			}
		}
		List<ManagedPropertyInfo> list = new List<ManagedPropertyInfo>();
		foreach (ManagedPropertyInfo allTextManagedProperty2 in allTextManagedProperties)
		{
			if (allTextManagedProperty2.Pid != 0 && hashSet.Contains(allTextManagedProperty2.Pid))
			{
				list.Add(allTextManagedProperty2);
			}
		}
		return list;
	}

	internal RankingTuner(SearchServiceApplication searchApplication, SearchObjectOwner searchObjectOwner)
	{
		if (searchApplication == null)
		{
			throw new ArgumentNullException("searchApplication");
		}
		if (searchObjectOwner == null)
		{
			throw new ArgumentNullException("searchObjectOwner");
		}
		Initialize(searchApplication, searchObjectOwner);
	}

	internal List<RankingModel> GetAllRankingModels(bool includeDrafts)
	{
		List<RankingModel> list = new List<RankingModel>();
		Ranking ranking = new Ranking(parent, RankingFilter.Administration, owner);
		if (!includeDrafts)
		{
			return ranking.GetRankingModels();
		}
		using SqlCommand command = SProcCommandWithOwnerParameters("dbo.proc_MSS_GetAllRankingModelsForOwner");
		SqlDataReader sqlDataReader = SettingsDBSqlSession.ExecuteReader(command);
		try
		{
			while (sqlDataReader.Read())
			{
				RankingModel rankingModel = new RankingModel(ranking, (Guid)sqlDataReader["ModelId"], (Guid)sqlDataReader["InternalModelId"], (bool)sqlDataReader["IsDefault"], (bool)sqlDataReader["IsBuiltIn"], (string)sqlDataReader["ModelXml"], (DateTime)sqlDataReader["LastModified"], (Guid)sqlDataReader["SourceId"], (string)sqlDataReader["ModelName"], (string)sqlDataReader["ModelDescription"]);
				rankingModel.rankingManager = ranking;
				list.Add(rankingModel);
			}
			return list;
		}
		finally
		{
			sqlDataReader.Close();
		}
	}

	internal TunableRankingModel GetTunableModelDetails(Guid modelId)
	{
		TunableRankingModel result = null;
		using SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_GetTuningModelDetails");
		sqlCommand.Parameters.Add("@ModelId", SqlDbType.UniqueIdentifier).Value = modelId;
		SqlDataReader sqlDataReader = SettingsDBSqlSession.ExecuteReader(sqlCommand);
		try
		{
			while (sqlDataReader.Read())
			{
				Guid baseModelId = Guid.Empty;
				if (sqlDataReader["BaseModelId"].GetType() != Type.GetType("System.DBNull"))
				{
					baseModelId = (Guid)sqlDataReader["BaseModelId"];
				}
				string name = (string)sqlDataReader["ModelName"];
				bool isBuiltIn = (bool)sqlDataReader["IsBuiltIn"];
				DateTime lastModified = (DateTime)sqlDataReader["LastModified"];
				Guid lastSavedModelId = Guid.Empty;
				if (sqlDataReader["LastSavedModelId"].GetType() != Type.GetType("System.DBNull"))
				{
					lastSavedModelId = (Guid)sqlDataReader["LastSavedModelId"];
				}
				Guid sourceId = (Guid)sqlDataReader["SourceId"];
				string selectedStaticFeatures = (string)sqlDataReader["StaticFeaturesToTune"];
				string selectedStreams = (string)sqlDataReader["DynamicFeaturesToTune"];
				int sessionId = -1;
				if (sqlDataReader["SessionId"].GetType() != Type.GetType("System.DBNull"))
				{
					sessionId = (int)sqlDataReader["SessionId"];
				}
				result = new TunableRankingModel(modelId, name, isBuiltIn, baseModelId, lastModified, lastSavedModelId, sourceId, selectedStaticFeatures, selectedStreams, sessionId);
			}
			return result;
		}
		finally
		{
			sqlDataReader.Close();
		}
	}

	internal int SetTunableModelDetails(TunableRankingModel trm)
	{
		Guid id = trm.Id;
		string name = trm.Name;
		Guid baseModelId = trm.BaseModelId;
		Guid lastSavedModelId = trm.LastSavedModelId;
		Guid sourceId = trm.SourceId;
		string[] staticFeaturesToTune = trm.StaticFeaturesToTune;
		string[] dynamicFeaturesToTune = trm.DynamicFeaturesToTune;
		StringBuilder stringBuilder = new StringBuilder();
		StringBuilder stringBuilder2 = new StringBuilder();
		for (int i = 0; i < staticFeaturesToTune.Length; i++)
		{
			if (stringBuilder.Length > 0)
			{
				stringBuilder.Append(TunableRankingModel.SemiColon);
			}
			stringBuilder.Append(staticFeaturesToTune[i]);
		}
		for (int j = 0; j < dynamicFeaturesToTune.Length; j++)
		{
			if (stringBuilder2.Length > 0)
			{
				stringBuilder2.Append(TunableRankingModel.SemiColon);
			}
			stringBuilder2.Append(dynamicFeaturesToTune[j]);
		}
		int num = 0;
		using SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_SetTuningModelDetails");
		sqlCommand.Parameters.Add("@RetVal", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@ModelId", SqlDbType.UniqueIdentifier).Value = id;
		sqlCommand.Parameters.Add("@ModelName", SqlDbType.NVarChar).Value = name;
		sqlCommand.Parameters.Add("@BaseModelId", SqlDbType.UniqueIdentifier).Value = baseModelId;
		sqlCommand.Parameters.Add("@LastSavedModelId", SqlDbType.UniqueIdentifier).Value = lastSavedModelId;
		sqlCommand.Parameters.Add("@SourceId", SqlDbType.UniqueIdentifier).Value = sourceId;
		sqlCommand.Parameters.Add("@StaticFeaturesToTune", SqlDbType.NVarChar).Value = stringBuilder.ToString();
		sqlCommand.Parameters.Add("@DynamicFeaturesToTune", SqlDbType.NVarChar).Value = stringBuilder2.ToString();
		SettingsDBSqlSession.ExecuteNonQuery(sqlCommand);
		return (int)sqlCommand.Parameters["@RetVal"].Value;
	}

	internal bool IsManuallyTunableModel(Guid rankingModelId)
	{
		Ranking ranking = new Ranking(parent, owner);
		return new Microsoft.Office.Server.Search.RankerTuning.RankingModelParser(ranking.RankingModels[rankingModelId].RankingModelXML, FriendlyNameToPidMap(), restrictToLinear: true)?.HasManuallyTunableModel ?? false;
	}

	internal int CopyModelForTuning(Guid baseModelId, Guid newModelId, Guid newDraftModelId, Guid sourceId, string newModelName, bool restrictToLinear)
	{
		Ranking ranking = new Ranking(parent, RankingFilter.Query, owner);
		RankingModel rankingModel = ranking.GetRankingModels().Find((RankingModel x) => x.ID == baseModelId);
		if (rankingModel == null)
		{
			throw new InvalidOperationException();
		}
		string descriptionForTRM = GetDescriptionForTRM(rankingModel.Description);
		foreach (RankingModel allRankingModel in GetAllRankingModels(includeDrafts: true))
		{
			if (string.Compare(allRankingModel.Name, newModelName, StringComparison.InvariantCultureIgnoreCase) == 0)
			{
				return -2;
			}
		}
		Microsoft.Office.Server.Search.RankerTuning.RankingModelParser rankingModelParser = new Microsoft.Office.Server.Search.RankerTuning.RankingModelParser(rankingModel.RankingModelXML, FriendlyNameToPidMap(), restrictToLinear);
		if (restrictToLinear && !rankingModelParser.HasManuallyTunableModel)
		{
			return -3;
		}
		string internalModelXML = rankingModelParser.NewTunableModelFromRanker(newModelId);
		string rankingModelXml = Microsoft.Office.Server.Search.RankerTuning.RankingModelParser.UpdateRankingModelNameAndDescription(internalModelXML, newModelName, descriptionForTRM);
		Ranking ranking2 = new Ranking(parent, owner);
		ranking2.RankingModels.CreateFromXML(rankingModelXml);
		if (!rankingModel.IsBuiltIn)
		{
			CopyTRMProperties(rankingModel.ID, newModelId, Guid.Empty, newModelName);
		}
		int num = 0;
		using (SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_SetTuningModelCopy"))
		{
			sqlCommand.Parameters.Add("@RetVal", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
			sqlCommand.Parameters.Add("@ModelId", SqlDbType.UniqueIdentifier).Value = rankingModel.ID;
			sqlCommand.Parameters.Add("@NewModelId", SqlDbType.UniqueIdentifier).Value = newModelId;
			SettingsDBSqlSession.ExecuteNonQuery(sqlCommand);
			num = (int)sqlCommand.Parameters["@RetVal"].Value;
		}
		if (num == 0)
		{
			CreateDraftModelForTuning(newModelId, newDraftModelId, restrictToLinear);
		}
		return num;
	}

	internal int SaveTuningModel(Guid modelId, Guid draftModelId, string modelName, bool restrictToLinear)
	{
		RankingModel rankingModel = GetRankingModel(draftModelId);
		RankingModel rankingModel2 = GetRankingModel(modelId);
		if (rankingModel == null || rankingModel2 == null)
		{
			return -1;
		}
		int num = 0;
		using (SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_SaveTuningModel"))
		{
			sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
			sqlCommand.Parameters.Add("@ModelId", SqlDbType.UniqueIdentifier).Value = modelId;
			sqlCommand.Parameters.Add("@DraftModelId", SqlDbType.UniqueIdentifier).Value = draftModelId;
			SettingsDBSqlSession.ExecuteNonQuery(sqlCommand);
			num = (int)sqlCommand.Parameters["@ReturnValue"].Value;
		}
		if (num != 0)
		{
			return -1;
		}
		new Ranking(parent, owner);
		string descriptionForTRM = GetDescriptionForTRM(rankingModel2.Description);
		Microsoft.Office.Server.Search.RankerTuning.RankingModelParser rankingModelParser = new Microsoft.Office.Server.Search.RankerTuning.RankingModelParser(rankingModel.RankingModelXML, FriendlyNameToPidMap(), restrictToLinear);
		string internalModelXML = rankingModelParser.NewTunableModelFromRanker(modelId);
		rankingModel2.RankingModelXML = Microsoft.Office.Server.Search.RankerTuning.RankingModelParser.UpdateRankingModelNameAndDescription(internalModelXML, modelName, descriptionForTRM);
		rankingModel2.Name = modelName;
		rankingModel2.Description = descriptionForTRM;
		rankingModel2.Update();
		CopyTRMProperties(draftModelId, modelId, modelId, modelName);
		return DeleteDraftTuningModel(draftModelId);
	}

	internal int CreateDraftModelForTuning(Guid modelId, Guid newDraftModelId, bool restrictToLinear)
	{
		RankingModel rankingModel = GetRankingModel(modelId);
		if (rankingModel == null)
		{
			return -1;
		}
		string name = rankingModel.Name;
		string descriptionForTRM = GetDescriptionForTRM(rankingModel.Description);
		Microsoft.Office.Server.Search.RankerTuning.RankingModelParser rankingModelParser = new Microsoft.Office.Server.Search.RankerTuning.RankingModelParser(rankingModel.RankingModelXML, FriendlyNameToPidMap(), restrictToLinear);
		if (restrictToLinear && !rankingModelParser.HasManuallyTunableModel)
		{
			return -3;
		}
		string internalModelXML = rankingModelParser.NewTunableModelFromRanker(newDraftModelId);
		string rankingModelXml = Microsoft.Office.Server.Search.RankerTuning.RankingModelParser.UpdateRankingModelNameAndDescription(internalModelXML, name, descriptionForTRM);
		Ranking ranking = new Ranking(parent, owner);
		ranking.RankingModels.CreateFromXML(rankingModelXml);
		CopyTRMProperties(modelId, newDraftModelId, modelId, name);
		int num = 0;
		using SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_SetDraftTuningModel");
		sqlCommand.Parameters.Add("@RetVal", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@ModelId", SqlDbType.UniqueIdentifier).Value = modelId;
		sqlCommand.Parameters.Add("@DraftModelId", SqlDbType.UniqueIdentifier).Value = newDraftModelId;
		SettingsDBSqlSession.ExecuteNonQuery(sqlCommand);
		return (int)sqlCommand.Parameters["@RetVal"].Value;
	}

	internal int BeginTuningSession(Guid draftModelId)
	{
		int num = 0;
		using SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_BeginTuningSession");
		sqlCommand.Parameters.Add("@RetVal", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@DraftModelId", SqlDbType.UniqueIdentifier).Value = draftModelId;
		SettingsDBSqlSession.ExecuteNonQuery(sqlCommand);
		return (int)sqlCommand.Parameters["@RetVal"].Value;
	}

	internal bool VerifyTuningSession(Guid draftModelId, int sessionId)
	{
		bool flag = false;
		using SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_VerifyTuningSession");
		sqlCommand.Parameters.Add("@RetVal", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@DraftModelId", SqlDbType.UniqueIdentifier).Value = draftModelId;
		sqlCommand.Parameters.Add("@SessionId", SqlDbType.Int).Value = sessionId;
		SettingsDBSqlSession.ExecuteNonQuery(sqlCommand);
		return (int)sqlCommand.Parameters["@RetVal"].Value == 0;
	}

	internal int DeleteDraftTuningModel(Guid draftModelId)
	{
		int num = 0;
		using SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_CleanupDraftTuningModelInfo");
		sqlCommand.Parameters.Add("@RetVal", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@ModelId", SqlDbType.UniqueIdentifier).Value = draftModelId;
		SettingsDBSqlSession.ExecuteNonQuery(sqlCommand);
		return (int)sqlCommand.Parameters["@RetVal"].Value;
	}

	internal int DeleteTuningModel(Guid modelId)
	{
		RankingModel rankingModel = GetRankingModel(modelId);
		if (rankingModel == null)
		{
			return -1;
		}
		TunableRankingModel tunableModelDetails = GetTunableModelDetails(modelId);
		if (tunableModelDetails.IsBuiltIn)
		{
			return -1;
		}
		List<RankingModel> list = new List<RankingModel>();
		list.Add(rankingModel);
		List<RankingModel> list2 = list;
		Ranking ranking = new Ranking(parent, owner);
		foreach (RankingModel rankingModel2 in ranking.RankingModels)
		{
			if (!rankingModel2.IsBuiltIn && !(rankingModel2.ID == modelId))
			{
				TunableRankingModel tunableModelDetails2 = GetTunableModelDetails(rankingModel2.ID);
				if (tunableModelDetails2 != null && tunableModelDetails2.LastSavedModelId == modelId)
				{
					list2.Add(rankingModel2);
				}
			}
		}
		int num = 0;
		using (SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_DeleteTuningModel"))
		{
			sqlCommand.Parameters.Add("@RetVal", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
			sqlCommand.Parameters.Add("@ModelId", SqlDbType.UniqueIdentifier).Value = modelId;
			SettingsDBSqlSession.ExecuteNonQuery(sqlCommand);
			num = (int)sqlCommand.Parameters["@RetVal"].Value;
		}
		if (num == 0)
		{
			foreach (RankingModel item in list2)
			{
				ranking.Database.RemoveRankingModel(ranking, item);
			}
		}
		return num;
	}

	internal List<QuerySet> GetAllQuerySets(Guid rankingModelId)
	{
		List<QuerySet> list = new List<QuerySet>();
		using SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_GetAllTuningQuerySets");
		sqlCommand.Parameters.Add("@ModelId", SqlDbType.UniqueIdentifier).Value = rankingModelId;
		SqlDataReader sqlDataReader = SettingsDBSqlSession.ExecuteReader(sqlCommand);
		try
		{
			while (sqlDataReader.Read())
			{
				int querySetId = (int)sqlDataReader["Id"];
				string sqlText = (string)sqlDataReader["Name"];
				list.Add(new QuerySet(querySetId, Microsoft.Office.Server.Search.RankerTuning.RankerTuningUtils.UnEscapeStringFromSql(sqlText), rankingModelId));
			}
		}
		finally
		{
			sqlDataReader.Close();
		}
		return list;
	}

	internal int CreateOrUpdateQuerySet(int Id, string Name, Guid ModelId)
	{
		int num = -1;
		using SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_SetTuningQuerySet");
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@QuerySetId", SqlDbType.Int).Value = Id;
		sqlCommand.Parameters.Add("@Name", SqlDbType.NVarChar).Value = Microsoft.Office.Server.Search.RankerTuning.RankerTuningUtils.EscapeStringForSql(Name);
		sqlCommand.Parameters.Add("@ModelId", SqlDbType.UniqueIdentifier).Value = ModelId;
		try
		{
			SettingsDBSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			if (ex.Number != 2601)
			{
				throw;
			}
			num = -2601;
		}
		return (int)sqlCommand.Parameters["@ReturnValue"].Value;
	}

	internal int DeleteQuerySet(int Id)
	{
		int num = 0;
		using SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_DeleteTuningQuerySet");
		sqlCommand.Parameters.Add("@ReturnValue", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
		sqlCommand.Parameters.Add("@QuerySetId", SqlDbType.Int).Value = Id;
		SettingsDBSqlSession.ExecuteNonQuery(sqlCommand);
		return (int)sqlCommand.Parameters["@ReturnValue"].Value;
	}

	internal List<TuningQuery> SampleQueriesForTuning(QuerySetConstructionMethods samplingMethod, int numQueries, Guid sourceId)
	{
		if (parent.LinksStores.Count == 0 || numQueries == 0)
		{
			return new List<TuningQuery>();
		}
		string cmdText = string.Empty;
		switch (samplingMethod)
		{
		case QuerySetConstructionMethods.FREQUENCY:
			cmdText = "dbo.proc_MSS_SampleQueriesFrequencyBased";
			break;
		case QuerySetConstructionMethods.RANDOM:
			cmdText = "dbo.proc_MSS_SampleQueriesRandom";
			break;
		}
		int num = numQueries * 2 / parent.LinksStores.Count;
		List<TuningQuery> list = new List<TuningQuery>();
		List<string> list2 = new List<string>();
		List<int> list3 = new List<int>();
		List<int> list4 = new List<int>();
		foreach (LinksStore item in (IEnumerable<LinksStore>)parent.LinksStores)
		{
			SqlSession sqlSession = item.Database.SqlSession;
			using SqlCommand sqlCommand = new SqlCommand(cmdText);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@NumberOfQueries", SqlDbType.Int).Value = num;
			sqlCommand.Parameters.Add("@SourceId", SqlDbType.UniqueIdentifier).Value = sourceId;
			sqlCommand.Parameters.Add("@TenantId", SqlDbType.UniqueIdentifier).Value = owner.SPSiteSubscriptionId;
			sqlCommand.Parameters.Add("@SiteId", SqlDbType.UniqueIdentifier).Value = owner.SPSiteId;
			sqlCommand.Parameters.Add("@WebId", SqlDbType.UniqueIdentifier).Value = owner.SPWebId;
			SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sqlCommand);
			try
			{
				while (sqlDataReader.Read())
				{
					string text = (string)sqlDataReader["UserQuery"];
					if (!string.IsNullOrWhiteSpace(text) && !string.IsNullOrEmpty(text) && !list2.Contains(text))
					{
						list2.Add(text);
						list4.Add(list3.Count);
						list3.Add(text.GetHashCode());
						TuningQuery tuningQuery = new TuningQuery(-1, text, -1);
						if (sqlDataReader["LcidContext"].GetType() != Type.GetType("System.DBNull"))
						{
							int num2 = (int)sqlDataReader["LcidContext"];
							tuningQuery.ContextValues.Add(new TuningQueryContext(Microsoft.Office.Server.Search.RankerTuning.RankerTuningConstants.LanguageIdQueryContextKey, num2.ToString()));
						}
						if (sqlDataReader["UserContext"].GetType() != Type.GetType("System.DBNull"))
						{
							string val = (string)sqlDataReader["UserContext"];
							tuningQuery.ContextValues.Add(new TuningQueryContext(Microsoft.Office.Server.Search.RankerTuning.RankerTuningConstants.UserIdQueryContextKey, val));
						}
						list.Add(tuningQuery);
					}
				}
			}
			finally
			{
				sqlDataReader.Close();
			}
		}
		int count = list.Count;
		if (count > numQueries)
		{
			int[] keys = list3.ToArray();
			int[] array = list4.ToArray();
			Array.Sort(keys, array);
			List<TuningQuery> list5 = new List<TuningQuery>();
			for (int i = 0; i < numQueries; i++)
			{
				list5.Add(list[array[i]]);
			}
			return list5;
		}
		return list;
	}

	internal List<TuningQuery> GetQueriesInQuerySet(int QuerySetId)
	{
		List<TuningQuery> list = new List<TuningQuery>();
		using SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_GetQueriesInTuningQuerySet");
		sqlCommand.Parameters.Add("@QuerySetId", SqlDbType.Int).Value = QuerySetId;
		SqlDataReader sqlDataReader = SettingsDBSqlSession.ExecuteReader(sqlCommand);
		try
		{
			while (sqlDataReader.Read())
			{
				int qId = (int)sqlDataReader["QueryId"];
				string sqlText = (string)sqlDataReader["UserQuery"];
				list.Add(new TuningQuery(qId, Microsoft.Office.Server.Search.RankerTuning.RankerTuningUtils.UnEscapeStringFromSql(sqlText), QuerySetId));
			}
			return list;
		}
		finally
		{
			sqlDataReader.Close();
		}
	}

	internal int AddQueryToQuerySet(int QuerySetId, string userQuery)
	{
		int num = -1;
		using SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_AddTuningQuery");
		sqlCommand.Parameters.Add("@QuerySetId", SqlDbType.Int).Value = QuerySetId;
		sqlCommand.Parameters.Add("@UserQuery", SqlDbType.NVarChar).Value = Microsoft.Office.Server.Search.RankerTuning.RankerTuningUtils.EscapeStringForSql(userQuery);
		sqlCommand.Parameters.Add("@RetVal", SqlDbType.Int);
		sqlCommand.Parameters["@RetVal"].Direction = ParameterDirection.ReturnValue;
		SettingsDBSqlSession.ExecuteNonQuery(sqlCommand);
		return (int)sqlCommand.Parameters["@RetVal"].Value;
	}

	internal int DeleteQueryFromSet(int QuerySetId, string userQuery)
	{
		using (SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_DeleteTuningQuery"))
		{
			sqlCommand.Parameters.Add("@QuerySetId", SqlDbType.Int).Value = QuerySetId;
			sqlCommand.Parameters.Add("@UserQuery", SqlDbType.NVarChar).Value = Microsoft.Office.Server.Search.RankerTuning.RankerTuningUtils.EscapeStringForSql(userQuery);
			SettingsDBSqlSession.ExecuteNonQuery(sqlCommand);
		}
		return 0;
	}

	internal int AddTuningDocument(string Url)
	{
		int num = -1;
		string text;
		try
		{
			text = (JudgedDocument.NormalizeUrl ? UrlNormalizationUtils.NormalizeUrl(Url) : Url);
		}
		catch (UriFormatException)
		{
			text = Url;
		}
		using SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_AddTuningDocument");
		sqlCommand.Parameters.Add("@Url", SqlDbType.NVarChar).Value = text;
		sqlCommand.Parameters.Add("@UrlHash", SqlDbType.Int).Value = text.GetHashCode();
		sqlCommand.Parameters.Add("@RetVal", SqlDbType.Int);
		sqlCommand.Parameters["@RetVal"].Direction = ParameterDirection.ReturnValue;
		SettingsDBSqlSession.ExecuteNonQuery(sqlCommand);
		return (int)sqlCommand.Parameters["@RetVal"].Value;
	}

	internal int AddSingleJudgementForQuery(string UserQuery, string Url, short LabelId)
	{
		string text;
		try
		{
			text = (JudgedDocument.NormalizeUrl ? UrlNormalizationUtils.NormalizeUrl(Url) : Url);
		}
		catch (UriFormatException)
		{
			text = Url;
		}
		using SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_AddJudgement");
		sqlCommand.Parameters.Add("@Query", SqlDbType.NVarChar).Value = Microsoft.Office.Server.Search.RankerTuning.RankerTuningUtils.EscapeStringForSql(UserQuery);
		sqlCommand.Parameters.Add("@Url", SqlDbType.NVarChar).Value = text;
		sqlCommand.Parameters.Add("@UrlHash", SqlDbType.Int).Value = text.GetHashCode();
		sqlCommand.Parameters.Add("@LabelId", SqlDbType.SmallInt).Value = LabelId;
		sqlCommand.Parameters.Add("@RetVal", SqlDbType.Int);
		sqlCommand.Parameters["@RetVal"].Direction = ParameterDirection.ReturnValue;
		SettingsDBSqlSession.ExecuteNonQuery(sqlCommand);
		return (int)sqlCommand.Parameters["@RetVal"].Value;
	}

	internal int AddSingleJudgementForQuery(int QueryId, int DocId, short LabelId)
	{
		using SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_AddTuningJudgement");
		sqlCommand.Parameters.Add("@QueryId", SqlDbType.Int).Value = QueryId;
		sqlCommand.Parameters.Add("@DocId", SqlDbType.Int).Value = DocId;
		sqlCommand.Parameters.Add("@LabelId", SqlDbType.SmallInt).Value = LabelId;
		sqlCommand.Parameters.Add("@RetVal", SqlDbType.Int);
		sqlCommand.Parameters["@RetVal"].Direction = ParameterDirection.ReturnValue;
		SettingsDBSqlSession.ExecuteNonQuery(sqlCommand);
		return (int)sqlCommand.Parameters["@RetVal"].Value;
	}

	internal int AddJudgementsForQuery(TuningQuery queryWithJudgements)
	{
		int num = 0;
		SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_AddTuningJudgement");
		sqlCommand.Parameters.Add(new SqlParameter("@QueryId", SqlDbType.Int));
		sqlCommand.Parameters.Add(new SqlParameter("@DocId", SqlDbType.Int));
		sqlCommand.Parameters.Add(new SqlParameter("@LabelId", SqlDbType.SmallInt));
		sqlCommand.Parameters.Add("@RetVal", SqlDbType.Int);
		sqlCommand.Parameters["@RetVal"].Direction = ParameterDirection.ReturnValue;
		int queryId = queryWithJudgements.QueryId;
		foreach (JudgedDocument document in queryWithJudgements.Documents)
		{
			sqlCommand.Parameters["@QueryId"].Value = queryId;
			sqlCommand.Parameters["@DocId"].Value = document.DocId;
			sqlCommand.Parameters["@LabelId"].Value = (short)document.LabelId;
			SettingsDBSqlSession.ExecuteNonQuery(sqlCommand);
			if ((int)sqlCommand.Parameters["@RetVal"].Value == 0)
			{
				num++;
			}
		}
		return num;
	}

	internal List<JudgedDocument> GetJudgementsForTuningQuery(int QueryId)
	{
		SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_GetJudgementsForTuningQuery");
		sqlCommand.Parameters.Add("@QueryId", SqlDbType.Int).Value = QueryId;
		SqlDataReader sqlDataReader = SettingsDBSqlSession.ExecuteReader(sqlCommand);
		List<JudgedDocument> list = new List<JudgedDocument>();
		try
		{
			while (sqlDataReader.Read())
			{
				int dId = (int)sqlDataReader["DocId"];
				string url = (string)sqlDataReader["Url"];
				short lId = (short)sqlDataReader["LabelId"];
				list.Add(new JudgedDocument(dId, url, (TuningJudgementLabels)lId, QueryId));
			}
			return list;
		}
		finally
		{
			sqlDataReader.Close();
		}
	}

	internal List<JudgedDocument> GetJudgementsForQuery(string userQuery)
	{
		SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_GetJudgementsForQuery");
		sqlCommand.Parameters.Add("@Query", SqlDbType.NVarChar).Value = Microsoft.Office.Server.Search.RankerTuning.RankerTuningUtils.EscapeStringForSql(userQuery);
		SqlDataReader sqlDataReader = SettingsDBSqlSession.ExecuteReader(sqlCommand);
		List<JudgedDocument> list = new List<JudgedDocument>();
		try
		{
			while (sqlDataReader.Read())
			{
				int qId = (int)sqlDataReader["QueryId"];
				int dId = (int)sqlDataReader["DocId"];
				string url = (string)sqlDataReader["Url"];
				short lId = (short)sqlDataReader["LabelId"];
				list.Add(new JudgedDocument(dId, url, (TuningJudgementLabels)lId, qId));
			}
			return list;
		}
		finally
		{
			sqlDataReader.Close();
		}
	}

	internal int GetIdForContextKey(string ContextName)
	{
		int num = -1;
		using SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetTuningQueryContextId");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@ContextName", SqlDbType.NVarChar).Value = ContextName;
		sqlCommand.Parameters.Add("@ContextId", SqlDbType.Int);
		sqlCommand.Parameters["@ContextId"].Direction = ParameterDirection.ReturnValue;
		SettingsDBSqlSession.ExecuteNonQuery(sqlCommand);
		return (int)sqlCommand.Parameters["@ContextId"].Value;
	}

	internal int AddContextValueForTuningQuery(int QueryId, int ContextId, string ContextVal)
	{
		using SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_WriteTuningQueryContextValue");
		sqlCommand.Parameters.Add("@QueryId", SqlDbType.Int).Value = QueryId;
		sqlCommand.Parameters.Add("@ContextId", SqlDbType.Int).Value = ContextId;
		sqlCommand.Parameters.Add("@ContextValue", SqlDbType.NVarChar).Value = ContextVal;
		sqlCommand.Parameters.Add("@RetVal", SqlDbType.Int);
		sqlCommand.Parameters["@RetVal"].Direction = ParameterDirection.ReturnValue;
		SettingsDBSqlSession.ExecuteNonQuery(sqlCommand);
		return (int)sqlCommand.Parameters["@RetVal"].Value;
	}

	internal int AddContextValueFromKeyForTuningQuery(int QueryId, string ContextKey, string ContextVal)
	{
		int idForContextKey = GetIdForContextKey(ContextKey);
		if (idForContextKey == -1)
		{
			return idForContextKey;
		}
		return AddContextValueForTuningQuery(QueryId, idForContextKey, ContextVal);
	}

	internal List<TuningQueryContext> GetContextValuesForTuningQuery(int QueryId)
	{
		SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_GetContextValuesForTuningQuery");
		sqlCommand.Parameters.Add("@QueryId", SqlDbType.Int).Value = QueryId;
		SqlDataReader sqlDataReader = SettingsDBSqlSession.ExecuteReader(sqlCommand);
		List<TuningQueryContext> list = new List<TuningQueryContext>();
		try
		{
			while (sqlDataReader.Read())
			{
				string name = (string)sqlDataReader["ContextName"];
				string val = (string)sqlDataReader["ContextValue"];
				list.Add(new TuningQueryContext(name, val));
			}
			return list;
		}
		finally
		{
			sqlDataReader.Close();
		}
	}

	internal List<TuningQueryContext> PickContextValuesForQuery(string UserQuery)
	{
		SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_PickContextForQuery");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@UserQuery", SqlDbType.NVarChar).Value = Microsoft.Office.Server.Search.RankerTuning.RankerTuningUtils.EscapeStringForSql(UserQuery);
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@ChosenLcid", SqlDbType.Int);
		sqlParameter.Direction = ParameterDirection.Output;
		SqlParameter sqlParameter2 = sqlCommand.Parameters.Add("@ChosenUser", SqlDbType.NVarChar);
		sqlParameter2.Direction = ParameterDirection.Output;
		List<TuningQueryContext> list = new List<TuningQueryContext>();
		int num = -1;
		int num2 = -1;
		Random random = new Random();
		foreach (LinksStore item in (IEnumerable<LinksStore>)parent.LinksStores)
		{
			SqlSession sqlSession = item.Database.SqlSession;
			SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sqlCommand);
			try
			{
				sqlDataReader.Read();
				if (!sqlDataReader.HasRows)
				{
					continue;
				}
				if (sqlParameter.Value != null)
				{
					int num3 = Convert.ToInt32(sqlParameter.Value, CultureInfo.InvariantCulture);
					TuningQueryContext tuningQueryContext = new TuningQueryContext(Microsoft.Office.Server.Search.RankerTuning.RankerTuningConstants.LanguageIdQueryContextKey, num3.ToString());
					if (num == -1)
					{
						list.Add(tuningQueryContext);
						num = list.Count - 1;
					}
					else if (random.NextDouble() > 0.5)
					{
						list[num] = tuningQueryContext;
					}
				}
				if (sqlParameter2.Value != null)
				{
					string val = Convert.ToString(sqlParameter2.Value, CultureInfo.InvariantCulture);
					TuningQueryContext tuningQueryContext2 = new TuningQueryContext(Microsoft.Office.Server.Search.RankerTuning.RankerTuningConstants.UserIdQueryContextKey, val);
					if (num2 == -1)
					{
						list.Add(tuningQueryContext2);
						num2 = list.Count - 1;
					}
					else if (random.NextDouble() > 0.5)
					{
						list[num2] = tuningQueryContext2;
					}
				}
			}
			finally
			{
				sqlDataReader.Close();
			}
		}
		return list;
	}

	internal List<StaticFeature> TunableStaticFeaturesInDB(bool includeExotic)
	{
		List<StaticFeature> list = new List<StaticFeature>();
		foreach (KeyValuePair<string, ManagedPropertyInfo> allManagedProperty in GetAllManagedProperties())
		{
			if (allManagedProperty.Value.Pid != 0 && allManagedProperty.Value.Sortable && (allManagedProperty.Value.ManagedType == ManagedDataType.Integer || allManagedProperty.Value.ManagedType == ManagedDataType.Double || (includeExotic && allManagedProperty.Value.ManagedType == ManagedDataType.DateTime)))
			{
				int pid = allManagedProperty.Value.Pid;
				string name = allManagedProperty.Value.Name;
				list.Add(new StaticFeature(pid, name, 0.0));
			}
		}
		return list;
	}

	internal List<DynamicFeature> TunableDynamicFeaturesInDB(bool includeExotic)
	{
		List<ManagedPropertyInfo> list = new List<ManagedPropertyInfo>();
		foreach (KeyValuePair<string, ManagedPropertyInfo> allManagedProperty in GetAllManagedProperties())
		{
			if (allManagedProperty.Value.Pid != 0 && allManagedProperty.Value.ManagedType == ManagedDataType.Text)
			{
				list.Add(allManagedProperty.Value);
			}
		}
		List<DynamicFeature> list2 = new List<DynamicFeature>();
		foreach (ManagedPropertyInfo item in ApplyContextBasedShortlisting(list))
		{
			int pid = item.Pid;
			string name = item.Name;
			list2.Add(new DynamicFeature(pid, name, new List<double> { double.Epsilon }, double.Epsilon, 0.5));
			list2.Add(new DynamicFeature(pid, name, new List<double> { double.Epsilon }, new List<double> { 0.0, 1.0, 0.0, 0.0 }, TunableFeatureTypes.Proximity, Transformation.TransformationTypes.Linear, new List<double> { 1.0, 0.0, 10000.0 }));
			list2.Add(new DynamicFeature(pid, name, new List<double> { double.Epsilon }, new List<double> { 0.0, 1.0, 1.0, 0.0 }, TunableFeatureTypes.Proximity, Transformation.TransformationTypes.Linear, new List<double> { 1.0, 0.0, 10000.0 }));
			list2.Add(new DynamicFeature(pid, name, new List<double> { double.Epsilon }, new List<double> { 0.0, 1.0, 0.0, 1.0 }, TunableFeatureTypes.Proximity, Transformation.TransformationTypes.Linear, new List<double> { 1.0, 0.0, 10000.0 }));
			list2.Add(new DynamicFeature(pid, name, new List<double> { double.Epsilon }, new List<double> { 0.0, 1.0, 1.0, 1.0 }, TunableFeatureTypes.Proximity, Transformation.TransformationTypes.Linear, new List<double> { 1.0, 0.0, 10000.0 }));
			list2.Add(new DynamicFeature(pid, name, new List<double> { double.Epsilon }, new List<double> { 0.0 }, TunableFeatureTypes.GenericDynamic, Transformation.TransformationTypes.Linear, new List<double> { 1.0, 0.0, 10000.0 }));
			if (includeExotic)
			{
				DynamicFeature dynamicFeature = new DynamicFeature(pid, name, new List<double> { double.Epsilon }, new List<double> { 0.0, 1.0, 0.0, 0.0 }, TunableFeatureTypes.Proximity, Transformation.TransformationTypes.Linear, new List<double> { 1.0, 0.0, 0.0 });
				dynamicFeature.OptionalAttributes.Add("Proximity", "complete");
				list2.Add(dynamicFeature);
				DynamicFeature dynamicFeature2 = new DynamicFeature(pid, name, new List<double> { double.Epsilon }, new List<double> { 0.0, 1.0, 0.0, 0.0 }, TunableFeatureTypes.Proximity, Transformation.TransformationTypes.Linear, new List<double> { 1.0, 0.0, 0.0 });
				dynamicFeature2.OptionalAttributes.Add("Proximity", "perfect");
				list2.Add(dynamicFeature2);
				DynamicFeature dynamicFeature3 = new DynamicFeature(pid, name, new List<double> { double.Epsilon }, new List<double> { 0.0, 1.0, 0.0, 0.0 }, TunableFeatureTypes.Proximity, Transformation.TransformationTypes.Linear, new List<double> { 1.0, 0.0, 0.0 });
				dynamicFeature3.OptionalAttributes.Add("Proximity", "firstocc");
				list2.Add(dynamicFeature3);
			}
		}
		return list2;
	}

	internal Dictionary<int, string> PidToFriendlyNameMap()
	{
		Dictionary<int, string> dictionary = new Dictionary<int, string>();
		foreach (KeyValuePair<string, ManagedPropertyInfo> allManagedProperty in GetAllManagedProperties())
		{
			if (allManagedProperty.Value.Pid != 0)
			{
				int pid = allManagedProperty.Value.Pid;
				string name = allManagedProperty.Value.Name;
				if (!dictionary.ContainsKey(pid))
				{
					dictionary.Add(pid, name);
				}
			}
		}
		return dictionary;
	}

	internal Dictionary<string, int> FriendlyNameToPidMap()
	{
		Dictionary<string, int> dictionary = new Dictionary<string, int>();
		foreach (KeyValuePair<string, ManagedPropertyInfo> allManagedProperty in GetAllManagedProperties())
		{
			if (allManagedProperty.Value.Pid != 0)
			{
				int pid = allManagedProperty.Value.Pid;
				string name = allManagedProperty.Value.Name;
				if (!dictionary.ContainsKey(name))
				{
					dictionary.Add(name, pid);
				}
			}
		}
		return dictionary;
	}

	internal List<StaticFeature> TunableStaticFeaturesInModel(Guid modelId, bool restrictToLinear)
	{
		new Ranking(parent, owner);
		RankingModel rankingModel = GetRankingModel(modelId);
		if (rankingModel == null)
		{
			return new List<StaticFeature>();
		}
		Microsoft.Office.Server.Search.RankerTuning.RankingModelParser rankingModelParser = new Microsoft.Office.Server.Search.RankerTuning.RankingModelParser(rankingModel.RankingModelXML, FriendlyNameToPidMap(), restrictToLinear);
		Dictionary<int, string> allManagedProperties = PidToFriendlyNameMap();
		return rankingModelParser.TunableStaticFeaturesInModel(allManagedProperties);
	}

	internal List<DynamicFeature> TunableDynamicFeaturesInModel(Guid modelId, bool restrictToLinear)
	{
		new Ranking(parent, owner);
		RankingModel rankingModel = GetRankingModel(modelId);
		if (rankingModel == null)
		{
			return new List<DynamicFeature>();
		}
		Microsoft.Office.Server.Search.RankerTuning.RankingModelParser rankingModelParser = new Microsoft.Office.Server.Search.RankerTuning.RankingModelParser(rankingModel.RankingModelXML, FriendlyNameToPidMap(), restrictToLinear);
		Dictionary<int, string> allManagedProperties = PidToFriendlyNameMap();
		return rankingModelParser.TunableDynamicFeaturesInModel(allManagedProperties);
	}

	public int LogFeatureVectorForQDoc(int QueryId, int DocId, string rankLogXML, List<StaticFeature> staticFeaturesBeingExtracted, List<DynamicFeature> dynamicFeaturesBeingExtracted)
	{
		if (rankLogXML == null || rankLogXML.Length == 0)
		{
			return -1;
		}
		Microsoft.Office.Server.Search.Administration.RankLogParser rankLogParser = new Microsoft.Office.Server.Search.Administration.RankLogParser(rankLogXML);
		if (rankLogParser.ScoreDetails[0] == null && rankLogParser.ScoreDetails[1] == null)
		{
			return -1;
		}
		Features tuningFeatures = GetTuningFeatures();
		Microsoft.Office.Server.Search.RankerTuning.CoffinHelper coffinHelper = new Microsoft.Office.Server.Search.RankerTuning.CoffinHelper(parent, owner);
		Dictionary<int, double> StaticFeatures = new Dictionary<int, double>();
		Dictionary<int, double> DynamicFeatures = new Dictionary<int, double>();
		if (rankLogParser.ScoreDetails[1] != null)
		{
			coffinHelper.DecodeFeatureVectorForQDoc(rankLogParser.ScoreDetails[1].RankingFeatures, tuningFeatures, staticFeaturesBeingExtracted, dynamicFeaturesBeingExtracted, ref StaticFeatures, ref DynamicFeatures);
		}
		else
		{
			coffinHelper.DecodeFeatureVectorForQDoc(rankLogParser.ScoreDetails[0].RankingFeatures, tuningFeatures, staticFeaturesBeingExtracted, dynamicFeaturesBeingExtracted, ref StaticFeatures, ref DynamicFeatures);
		}
		DataTable dataTable = new DataTable();
		dataTable.Columns.Add("FeatureId", Type.GetType("System.Int32"));
		dataTable.Columns.Add("Value", Type.GetType("System.Double"));
		foreach (KeyValuePair<int, double> item in StaticFeatures)
		{
			DataRow dataRow = dataTable.NewRow();
			dataRow["FeatureId"] = item.Key;
			dataRow["Value"] = item.Value;
			dataTable.Rows.Add(dataRow);
		}
		DataTable dataTable2 = new DataTable();
		dataTable2.Columns.Add("FeatureId", Type.GetType("System.Int32"));
		dataTable2.Columns.Add("Value", Type.GetType("System.Double"));
		foreach (KeyValuePair<int, double> item2 in DynamicFeatures)
		{
			DataRow dataRow2 = dataTable2.NewRow();
			dataRow2["FeatureId"] = item2.Key;
			dataRow2["Value"] = item2.Value;
			dataTable2.Rows.Add(dataRow2);
		}
		using SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_AddFeatureVectorForQDoc");
		sqlCommand.Parameters.Add("@QueryId", SqlDbType.Int).Value = QueryId;
		sqlCommand.Parameters.Add("@DocId", SqlDbType.Int).Value = DocId;
		sqlCommand.Parameters.AddWithValue("@StaticFtrs", dataTable);
		sqlCommand.Parameters.AddWithValue("@DynamicFtrs", dataTable2);
		sqlCommand.Parameters.Add("@RetVal", SqlDbType.Int);
		sqlCommand.Parameters["@RetVal"].Direction = ParameterDirection.ReturnValue;
		SettingsDBSqlSession.ExecuteNonQuery(sqlCommand);
		return (int)sqlCommand.Parameters["@RetVal"].Value;
	}

	internal int LogEvaluation(Guid modelId, int QueryId, DisplayMetrics MetricType, double Value)
	{
		using SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_AddTuningEvaluation");
		sqlCommand.Parameters.Add("@ModelId", SqlDbType.UniqueIdentifier).Value = modelId;
		sqlCommand.Parameters.Add("@QueryId", SqlDbType.Int).Value = QueryId;
		sqlCommand.Parameters.Add("@MetricId", SqlDbType.Int).Value = (int)MetricType;
		sqlCommand.Parameters.Add("@Value", SqlDbType.Float).Value = Value;
		sqlCommand.Parameters.Add("@RetVal", SqlDbType.Int);
		sqlCommand.Parameters["@RetVal"].Direction = ParameterDirection.ReturnValue;
		SettingsDBSqlSession.ExecuteNonQuery(sqlCommand);
		return (int)sqlCommand.Parameters["@RetVal"].Value;
	}

	internal int LogEvaluationRun(Guid modelId, int QuerySetId, DisplayMetrics MetricType, double Value)
	{
		using SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_AddTuningEvaluationRun");
		sqlCommand.Parameters.Add("@ModelId", SqlDbType.UniqueIdentifier).Value = modelId;
		sqlCommand.Parameters.Add("@QuerySetId", SqlDbType.Int).Value = QuerySetId;
		sqlCommand.Parameters.Add("@MetricId", SqlDbType.Int).Value = (int)MetricType;
		sqlCommand.Parameters.Add("@Value", SqlDbType.Float).Value = Value;
		sqlCommand.Parameters.Add("@RetVal", SqlDbType.Int);
		sqlCommand.Parameters["@RetVal"].Direction = ParameterDirection.ReturnValue;
		SettingsDBSqlSession.ExecuteNonQuery(sqlCommand);
		return (int)sqlCommand.Parameters["@RetVal"].Value;
	}

	internal Dictionary<int, double> GetAggregateMetricsForModel(Guid rankingModelId, DisplayMetrics MetricType)
	{
		SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_GetTuningEvaluationRuns");
		sqlCommand.Parameters.Add("@ModelId", SqlDbType.UniqueIdentifier).Value = rankingModelId;
		sqlCommand.Parameters.Add("@MetricId", SqlDbType.Int).Value = (int)MetricType;
		SqlDataReader sqlDataReader = SettingsDBSqlSession.ExecuteReader(sqlCommand);
		Dictionary<int, double> dictionary = new Dictionary<int, double>();
		try
		{
			while (sqlDataReader.Read())
			{
				int key = (int)sqlDataReader["QuerySetId"];
				double value = (double)sqlDataReader["Value"];
				dictionary.Add(key, value);
			}
			return dictionary;
		}
		finally
		{
			sqlDataReader.Close();
		}
	}

	internal Dictionary<int, double> GetQueryLevelMetricsForModel(Guid rankingModelId, int QuerySetId, DisplayMetrics MetricType)
	{
		SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_GetTuningEvaluations");
		sqlCommand.Parameters.Add("@ModelId", SqlDbType.UniqueIdentifier).Value = rankingModelId;
		sqlCommand.Parameters.Add("@QuerySetId", SqlDbType.Int).Value = QuerySetId;
		sqlCommand.Parameters.Add("@MetricId", SqlDbType.Int).Value = (int)MetricType;
		SqlDataReader sqlDataReader = SettingsDBSqlSession.ExecuteReader(sqlCommand);
		Dictionary<int, double> dictionary = new Dictionary<int, double>();
		try
		{
			while (sqlDataReader.Read())
			{
				int key = (int)sqlDataReader["QueryId"];
				double value = (double)sqlDataReader["Value"];
				dictionary.Add(key, value);
			}
			return dictionary;
		}
		finally
		{
			sqlDataReader.Close();
		}
	}

	internal TuningQuery GetTuningQuery(int QueryId)
	{
		string uQuery = null;
		int qSId = int.MinValue;
		using (SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_GetTuningQuery"))
		{
			sqlCommand.Parameters.Add("@QueryId", SqlDbType.Int).Value = QueryId;
			SqlDataReader sqlDataReader = SettingsDBSqlSession.ExecuteReader(sqlCommand);
			try
			{
				sqlDataReader.Read();
				if (sqlDataReader.HasRows)
				{
					qSId = (int)sqlDataReader["QuerySetId"];
					uQuery = (string)sqlDataReader["UserQuery"];
				}
			}
			finally
			{
				sqlDataReader.Close();
			}
		}
		return new TuningQuery(QueryId, uQuery, qSId);
	}

	internal JudgedDocument GetTuningDocument(int DocId)
	{
		string url = null;
		using (SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_GetTuningDocument"))
		{
			sqlCommand.Parameters.Add("@DocId", SqlDbType.Int).Value = DocId;
			SqlDataReader sqlDataReader = SettingsDBSqlSession.ExecuteReader(sqlCommand);
			try
			{
				sqlDataReader.Read();
				if (sqlDataReader.HasRows)
				{
					url = (string)sqlDataReader["Url"];
				}
			}
			finally
			{
				sqlDataReader.Close();
			}
		}
		return new JudgedDocument(DocId, url, TuningJudgementLabels.Unjudged, -1);
	}

	internal int SetTuningFeatureID(string featureName, bool isStatic, int PID, double defaultValue)
	{
		using SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_SetTuningFeature");
		sqlCommand.Parameters.Add("@FeatureName", SqlDbType.NVarChar).Value = featureName;
		sqlCommand.Parameters.Add("@IsStatic", SqlDbType.Bit).Value = isStatic;
		sqlCommand.Parameters.Add("@PID", SqlDbType.Int).Value = PID;
		sqlCommand.Parameters.Add("@DefaultValue", SqlDbType.Float).Value = defaultValue;
		sqlCommand.Parameters.Add("@RetVal", SqlDbType.Int);
		sqlCommand.Parameters["@RetVal"].Direction = ParameterDirection.ReturnValue;
		SettingsDBSqlSession.ExecuteNonQuery(sqlCommand);
		return (int)sqlCommand.Parameters["@RetVal"].Value;
	}

	internal Features GetTuningFeatures()
	{
		Features features = new Features();
		SqlCommand command = SProcCommandWithOwnerParameters("dbo.proc_MSS_GetAllTuningFeatures");
		SqlDataReader sqlDataReader = SettingsDBSqlSession.ExecuteReader(command);
		try
		{
			while (sqlDataReader.Read())
			{
				int id = (int)sqlDataReader["FeatureId"];
				string name = (string)sqlDataReader["Name"];
				bool isStatic = (bool)sqlDataReader["IsStatic"];
				int pID = (int)sqlDataReader["PID"];
				double defaulVal = (double)sqlDataReader["Default"];
				features.Add(new Feature(name, id, isStatic, defaulVal, pID));
			}
			return features;
		}
		finally
		{
			sqlDataReader.Close();
		}
	}

	internal Dictionary<int, double> GetStaticFeaturesForDoc(int DocId)
	{
		SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_GetStaticFeaturesForTuningDoc");
		sqlCommand.Parameters.Add("@DocId", SqlDbType.Int).Value = DocId;
		SqlDataReader sqlDataReader = SettingsDBSqlSession.ExecuteReader(sqlCommand);
		Dictionary<int, double> dictionary = new Dictionary<int, double>();
		try
		{
			while (sqlDataReader.Read())
			{
				int key = (int)sqlDataReader["FeatureId"];
				double num = (double)sqlDataReader["Value"];
				if (!dictionary.ContainsKey(key))
				{
					dictionary.Add(key, num);
				}
				else
				{
					dictionary[key] = Math.Max(num, dictionary[key]);
				}
			}
			return dictionary;
		}
		finally
		{
			sqlDataReader.Close();
		}
	}

	internal Dictionary<int, double> GetDynamicFeaturesForQDoc(int QueryId, int DocId)
	{
		SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_GetDynamicFeaturesForTuningQDoc");
		sqlCommand.Parameters.Add("@QueryId", SqlDbType.Int).Value = QueryId;
		sqlCommand.Parameters.Add("@DocId", SqlDbType.Int).Value = DocId;
		SqlDataReader sqlDataReader = SettingsDBSqlSession.ExecuteReader(sqlCommand);
		Dictionary<int, double> dictionary = new Dictionary<int, double>();
		try
		{
			while (sqlDataReader.Read())
			{
				int key = (int)sqlDataReader["FeatureId"];
				double num = (double)sqlDataReader["Value"];
				if (!dictionary.ContainsKey(key))
				{
					dictionary.Add(key, num);
				}
				else
				{
					dictionary[key] = Math.Max(num, dictionary[key]);
				}
			}
			return dictionary;
		}
		finally
		{
			sqlDataReader.Close();
		}
	}

	internal int WriteStaticFeatureForDoc(int DocID, int FeatureID, double Value)
	{
		using SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_AddStaticFeatureForTuningDocument");
		sqlCommand.Parameters.Add("@DocId", SqlDbType.Int).Value = DocID;
		sqlCommand.Parameters.Add("@FeatureId", SqlDbType.Int).Value = FeatureID;
		sqlCommand.Parameters.Add("@Value", SqlDbType.Float).Value = Value;
		sqlCommand.Parameters.Add("@RetVal", SqlDbType.Int);
		sqlCommand.Parameters["@RetVal"].Direction = ParameterDirection.ReturnValue;
		SettingsDBSqlSession.ExecuteNonQuery(sqlCommand);
		return (int)sqlCommand.Parameters["@RetVal"].Value;
	}

	internal int WriteDynamicFeatureForQDoc(int QueryID, int DocID, int FeatureID, double Value)
	{
		using SqlCommand sqlCommand = SProcCommandWithOwnerParameters("dbo.proc_MSS_AddDynamicFeatureForTuningQDoc");
		sqlCommand.Parameters.Add("@QueryId", SqlDbType.Int).Value = QueryID;
		sqlCommand.Parameters.Add("@DocId", SqlDbType.Int).Value = DocID;
		sqlCommand.Parameters.Add("@FeatureId", SqlDbType.Int).Value = FeatureID;
		sqlCommand.Parameters.Add("@Value", SqlDbType.Float).Value = Value;
		sqlCommand.Parameters.Add("@RetVal", SqlDbType.Int);
		sqlCommand.Parameters["@RetVal"].Direction = ParameterDirection.ReturnValue;
		SettingsDBSqlSession.ExecuteNonQuery(sqlCommand);
		return (int)sqlCommand.Parameters["@RetVal"].Value;
	}

	internal QuerySet AddSetForClicksOnHeadQueries(Guid rankingModelId, Guid sourceId)
	{
		string clicksOnHeadQueriesSetName = Microsoft.Office.Server.Search.RankerTuning.RankerTuningConstants.ClicksOnHeadQueriesSetName;
		int num = CreateOrUpdateQuerySet(-1, clicksOnHeadQueriesSetName, rankingModelId);
		QuerySet querySet = new QuerySet(num, clicksOnHeadQueriesSetName, rankingModelId);
		SqlCommand sqlCommand = new SqlCommand("dbo.proc_MSS_GetClickedUrlsForHeadQueries");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@TenantId", SqlDbType.UniqueIdentifier).Value = owner.SPSiteSubscriptionId;
		sqlCommand.Parameters.Add("@SiteId", SqlDbType.UniqueIdentifier).Value = owner.SPSiteId;
		sqlCommand.Parameters.Add("@WebId", SqlDbType.UniqueIdentifier).Value = owner.SPWebId;
		sqlCommand.Parameters.Add("@SourceId", SqlDbType.UniqueIdentifier).Value = sourceId;
		SqlDataReader sqlDataReader = SettingsDBSqlSession.ExecuteReader(sqlCommand);
		Dictionary<string, Dictionary<string, int>> dictionary = new Dictionary<string, Dictionary<string, int>>();
		try
		{
			while (sqlDataReader.Read())
			{
				string key = (string)sqlDataReader["UserQuery"];
				if (!dictionary.ContainsKey(key))
				{
					dictionary.Add(key, new Dictionary<string, int>());
				}
				string key2 = (string)sqlDataReader["Url"];
				int num2 = (int)sqlDataReader["ClickCount"];
				if (!dictionary[key].ContainsKey(key2))
				{
					dictionary[key].Add(key2, num2);
				}
				else
				{
					dictionary[key][key2] += num2;
				}
			}
		}
		finally
		{
			sqlDataReader.Close();
		}
		foreach (KeyValuePair<string, Dictionary<string, int>> item in dictionary)
		{
			if (item.Value.Count == 0)
			{
				continue;
			}
			string key3 = item.Key;
			int qId = AddQueryToQuerySet(num, key3);
			TuningQuery tuningQuery = new TuningQuery(qId, key3, num);
			foreach (KeyValuePair<string, int> item2 in item.Value)
			{
				string key4 = item2.Key;
				int dId = AddTuningDocument(key4);
				TuningJudgementLabels lId = ((item2.Value >= Microsoft.Office.Server.Search.RankerTuning.RankerTuningConstants.ClickCountThresholdForGood) ? TuningJudgementLabels.Good : TuningJudgementLabels.Bad);
				tuningQuery.AddJudgedDocument(new JudgedDocument(dId, key4, lId, qId));
			}
			AddJudgementsForQuery(tuningQuery);
			querySet.AddQuery(tuningQuery);
		}
		return querySet;
	}

	internal int CreateModel(Guid rankingModelId, Guid modelSource, string modelName, string modelDescription, List<StaticFeature> staticFeatures, List<DynamicFeature> dynamicFeatures, List<double> secondLayerWeights, List<double> secondLayerThresholds, double defaultWeight)
	{
		string text = Microsoft.Office.Server.Search.RankerTuning.RankingModelParser.CreateModelFromFeatures(rankingModelId, modelName, modelDescription, staticFeatures, dynamicFeatures, secondLayerWeights, secondLayerThresholds, defaultWeight);
		Ranking ranking = new Ranking(parent, owner);
		List<RankingModel> allRankingModels = GetAllRankingModels(includeDrafts: true);
		RankingModel rankingModel = allRankingModels.Find((RankingModel x) => x.ID == rankingModelId);
		if (rankingModel != null)
		{
			rankingModel.rankingManager = ranking;
			rankingModel.RankingModelXML = text;
			rankingModel.Update();
		}
		else
		{
			ranking.RankingModels.CreateFromXML(text);
		}
		return 0;
	}
}
