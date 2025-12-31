using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.IO;
using System.Linq;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.ClickPredict;
using Microsoft.Office.Server.Search.ClickPredict.Collections;
using Microsoft.Office.Server.Search.ClickPredict.Features;
using Microsoft.Office.Server.Search.ClickPredict.Gaussians;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Search.Query.Rules;

namespace Microsoft.Office.Server.Search.Administration;

internal class BlockClickPredictModel
{
	internal static readonly int OldestModelInDays = 7;

	protected static readonly double _PriorClickProbability = 0.45;

	protected static readonly double _PinnedClickProbability = 0.811;

	internal static readonly double ErrorPClick = 0.411;

	internal static readonly int TailQueryHash = -911;

	protected double NOISE_RATIO = 2.0;

	protected static readonly double TAU_SQUARED = 0.0001;

	protected static readonly int ADDITIONS_BETWEEN_SHRINK = 1;

	protected static readonly double EPSILON = 0.0;

	protected Random mRand;

	private static int[] mNumResultsToSample = new int[4] { 1, 2, 3, 5 };

	private static int[] mExtNovDupToSample = new int[3] { 0, 1, 2 };

	internal ProbitModel<QueryLogPageImpressionBlock> Model { get; set; }

	internal HashSet<int> QueryHead { get; set; }

	internal DateTime LastObservationTime { get; set; }

	internal BlockClickPredictModel()
	{
		ModelBuilder<QueryLogPageImpressionBlockFeatures> modelBuilder = new ModelBuilder<QueryLogPageImpressionBlockFeatures>
		{
			PriorClickProbability = _PriorClickProbability,
			NoiseRatio = NOISE_RATIO
		};
		Model = modelBuilder.BuildModel<QueryLogPageImpressionBlock>(modelBuilder.GetFeatureNames<QueryLogPageImpressionBlock>());
		QueryHead = new HashSet<int>();
		QueryHead.Add(TailQueryHash);
		LastObservationTime = DateTime.MinValue;
	}

	internal void CreateFromOOBPrior()
	{
		mRand = new Random(10);
		List<Tuple<string, int>> pseudoTrainingData = GetPseudoTrainingData();
		QueryLogPageImpressionBlock[] shuffledData = GetShuffledData(pseudoTrainingData);
		QueryLogPageImpressionBlock[] array = shuffledData;
		foreach (QueryLogPageImpressionBlock queryLogPageImpressionBlock in array)
		{
			Model.Train(queryLogPageImpressionBlock, queryLogPageImpressionBlock.Clicked);
		}
		foreach (Tuple<string, int> item2 in pseudoTrainingData)
		{
			string item = item2.Item1;
			Guid blockId = new Guid(item);
			List<double> source = TestOOBModel(blockId);
			source.Min();
			source.Max();
		}
		LastObservationTime = DateTime.UtcNow - TimeSpan.FromDays(OldestModelInDays);
	}

	internal static List<Tuple<string, int>> GetPseudoTrainingData()
	{
		List<Tuple<string, int>> list = new List<Tuple<string, int>>();
		int item = 18;
		list.Add(new Tuple<string, int>(Microsoft.Office.Server.Search.Query.Rules.QueryRuleDatabaseManager.PeopleNameQueryTransformId, 40));
		list.Add(new Tuple<string, int>(Microsoft.Office.Server.Search.Query.Rules.QueryRuleDatabaseManager.LocationPeopleQueryTransformId, item));
		list.Add(new Tuple<string, int>(Microsoft.Office.Server.Search.Query.Rules.QueryRuleDatabaseManager.PhoneNumberPeopleQueryTransformId, item));
		list.Add(new Tuple<string, int>(Microsoft.Office.Server.Search.Query.Rules.QueryRuleDatabaseManager.PeopleNamePeopleSourceQueryTransformId, item));
		list.Add(new Tuple<string, int>(Microsoft.Office.Server.Search.Query.Rules.QueryRuleDatabaseManager.SiteQueryTransformId, item));
		list.Add(new Tuple<string, int>(Microsoft.Office.Server.Search.Query.Rules.QueryRuleDatabaseManager.DocumentsByPeopleQueryTransformId, 15));
		list.Add(new Tuple<string, int>(Microsoft.Office.Server.Search.Query.Rules.QueryRuleDatabaseManager.PowerPointQueryTransformId, 15));
		list.Add(new Tuple<string, int>(Microsoft.Office.Server.Search.Query.Rules.QueryRuleDatabaseManager.WordQueryTransformId, 15));
		list.Add(new Tuple<string, int>(Microsoft.Office.Server.Search.Query.Rules.QueryRuleDatabaseManager.ExcelQueryTransformId, 15));
		int item2 = -18;
		list.Add(new Tuple<string, int>(Microsoft.Office.Server.Search.Query.Rules.QueryRuleDatabaseManager.DepartmentPeopleQueryTransformId, item2));
		list.Add(new Tuple<string, int>(Microsoft.Office.Server.Search.Query.Rules.QueryRuleDatabaseManager.DepartmentOrganicQueryTransformId, item2));
		list.Add(new Tuple<string, int>(Microsoft.Office.Server.Search.Query.Rules.QueryRuleDatabaseManager.JobTitleOrganicQueryTransformId, item2));
		list.Add(new Tuple<string, int>(Microsoft.Office.Server.Search.Query.Rules.QueryRuleDatabaseManager.JobTitlePeopleQueryTransformId, item2));
		list.Add(new Tuple<string, int>(Microsoft.Office.Server.Search.Query.Rules.QueryRuleDatabaseManager.LocationOrganicQueryTransformId, item2));
		list.Add(new Tuple<string, int>(Microsoft.Office.Server.Search.Query.Rules.QueryRuleDatabaseManager.PhoneNumberOrganicQueryTransformId, item2));
		list.Add(new Tuple<string, int>(Microsoft.Office.Server.Search.Query.Rules.QueryRuleDatabaseManager.PeopleExpertisePeopleSourceQueryTransformId, item2));
		list.Add(new Tuple<string, int>(Microsoft.Office.Server.Search.Query.Rules.QueryRuleDatabaseManager.PopularPeopleSearchQueryTransformId, item2));
		return list;
	}

	internal QueryLogPageImpressionBlock[] GetShuffledData(List<Tuple<string, int>> qTransClicks)
	{
		List<QueryLogPageImpressionBlock> list = new List<QueryLogPageImpressionBlock>();
		foreach (Tuple<string, int> qTransClick in qTransClicks)
		{
			string item = qTransClick.Item1;
			Guid blockId = new Guid(item);
			bool flag = qTransClick.Item2 > 0;
			int num = (flag ? qTransClick.Item2 : (-qTransClick.Item2));
			for (int i = 0; i < num; i++)
			{
				QueryLogPageImpressionBlock item2 = SamplePseudoFeatureVector(mRand, blockId, flag);
				list.Add(item2);
			}
		}
		double[] array = new double[list.Count];
		for (int j = 0; j < list.Count; j++)
		{
			array[j] = mRand.NextDouble();
		}
		QueryLogPageImpressionBlock[] array2 = list.ToArray();
		Array.Sort(array, array2);
		return array2;
	}

	internal List<double> TestOOBModel(Guid blockId)
	{
		List<double> list = new List<double>();
		QueryLogPageImpressionBlock queryLogPageImpressionBlock = SamplePseudoFeatureVector(mRand, blockId, click: true);
		int[] array = mExtNovDupToSample;
		foreach (int num in array)
		{
			queryLogPageImpressionBlock.ExternalNovelOrDupe = (QueryLogPageImpressionBlock.ExtNovelDupe)num;
			int[] array2 = mNumResultsToSample;
			foreach (int num2 in array2)
			{
				queryLogPageImpressionBlock.TotalResultsCount = num2;
				list.Add(Model.MeanPredictedProbClick(queryLogPageImpressionBlock));
			}
		}
		return list;
	}

	internal static QueryLogPageImpressionBlock SamplePseudoFeatureVector(Random ra, Guid blockId, bool click)
	{
		QueryLogPageImpressionBlock queryLogPageImpressionBlock = new QueryLogPageImpressionBlock();
		queryLogPageImpressionBlock.Clicked = click;
		queryLogPageImpressionBlock.BlockType = 0;
		queryLogPageImpressionBlock.BlockId = blockId;
		queryLogPageImpressionBlock.BlockPosition = 0;
		queryLogPageImpressionBlock.TotalResultsCount = PickAtRandom(ra, mNumResultsToSample);
		queryLogPageImpressionBlock.QueryConditionRuleType = 0;
		queryLogPageImpressionBlock.ExternalNovelOrDupe = (QueryLogPageImpressionBlock.ExtNovelDupe)PickAtRandom(ra, mExtNovDupToSample);
		queryLogPageImpressionBlock.QueryHash = TailQueryHash;
		return queryLogPageImpressionBlock;
	}

	private static int PickAtRandom(Random ra, int[] events)
	{
		int num = ra.Next(events.Length);
		return events[num];
	}

	internal void AddQueryHashToHead(int qHash)
	{
		if (!QueryHead.Contains(qHash))
		{
			QueryHead.Add(qHash);
		}
	}

	internal double Predict(QueryLogPageImpressionBlock x)
	{
		double errorPClick = ErrorPClick;
		IPredictor<QueryLogPageImpressionBlock> predictor = Model.CreatePredictor();
		try
		{
			IFeature<QueryLogPageImpressionBlock> feature = Model.Features.Single((IFeature<QueryLogPageImpressionBlock> f) => f.Name == "QueryHash");
			if (feature != null)
			{
				DictionaryFeature<QueryLogPageImpressionBlock, int, CloneableDictionary<int, GaussianWithTime>> dictionaryFeature = (DictionaryFeature<QueryLogPageImpressionBlock, int, CloneableDictionary<int, GaussianWithTime>>)feature;
				if (!dictionaryFeature.HasFeatureValue(x))
				{
					x.QueryHash = TailQueryHash;
				}
			}
			IFeature<QueryLogPageImpressionBlock> feature2 = Model.Features.Single((IFeature<QueryLogPageImpressionBlock> f) => f.Name == "BlockId");
			if (feature2 != null)
			{
				DictionaryFeature<QueryLogPageImpressionBlock, Guid, CloneableDictionary<Guid, GaussianWithTime>> dictionaryFeature2 = (DictionaryFeature<QueryLogPageImpressionBlock, Guid, CloneableDictionary<Guid, GaussianWithTime>>)feature2;
				if (!dictionaryFeature2.HasFeatureValue(x))
				{
					return _PinnedClickProbability;
				}
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1394529u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "BlockClickPredictModel: error accesing clickpredict model QueryHash cache: " + ex.Message);
		}
		finally
		{
			errorPClick = predictor.MeanPredictedProbClick(x);
		}
		return errorPClick;
	}

	internal void Update(QueryLogPageImpressionBlock x)
	{
		if (!QueryHead.Contains(x.QueryHash))
		{
			x.QueryHash = TailQueryHash;
		}
		Model.Train(x, x.Clicked);
		if (x.TimeStamp > LastObservationTime)
		{
			LastObservationTime = x.TimeStamp;
		}
	}

	internal void PruneQueryIds()
	{
		IFeature<QueryLogPageImpressionBlock> feature = Model.Features.Single((IFeature<QueryLogPageImpressionBlock> f) => f.Name == "QueryHash");
		DictionaryFeature<QueryLogPageImpressionBlock, int, CloneableDictionary<int, GaussianWithTime>> dictionaryFeature = (DictionaryFeature<QueryLogPageImpressionBlock, int, CloneableDictionary<int, GaussianWithTime>>)feature;
		int count = dictionaryFeature.Dictionary.Count;
		feature.FilterValues((SerializedFeatureValue value) => QueryHead.Contains(BitConverter.ToInt32(value.SerializedKey, 0)));
		int count2 = dictionaryFeature.Dictionary.Count;
		ULS.SendTraceTag(1394530u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "BlockClickPredictModel: pruned QueryId features from {0} to {1} ", count, count2);
	}

	internal void WriteModel(SearchServiceApplication searchApp, Guid tenantId)
	{
		MemoryStream memoryStream = new MemoryStream();
		BinaryWriter binaryWriter = new BinaryWriter(memoryStream);
		binaryWriter.Write(Model.Features.Length);
		IFeature<QueryLogPageImpressionBlock>[] features = Model.Features;
		foreach (IFeature<QueryLogPageImpressionBlock> feature in features)
		{
			binaryWriter.Write(feature.Id);
			binaryWriter.Write(feature.Name);
			feature.WriteToBinary(binaryWriter);
		}
		binaryWriter.Flush();
		SqlCommand sqlCommand = new SqlCommand("proc_MSS_WriteBlockRankingModel");
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@tenantId", SqlDbType.UniqueIdentifier).Value = tenantId;
		sqlCommand.Parameters.Add("@model", SqlDbType.Binary, -1).Value = memoryStream.ToArray();
		sqlCommand.Parameters.Add("@timestamp", SqlDbType.DateTime).Value = LastObservationTime;
		SqlSession searchSettingsStoreSqlSession = searchApp.SearchSettingsStoreSqlSession;
		searchSettingsStoreSqlSession.ExecuteNonQuery(sqlCommand);
	}
}
