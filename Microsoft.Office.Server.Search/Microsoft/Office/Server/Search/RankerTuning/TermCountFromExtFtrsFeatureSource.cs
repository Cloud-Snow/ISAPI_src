using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.RankerTuning;

internal class TermCountFromExtFtrsFeatureSource : Microsoft.Office.Server.Search.RankerTuning.ISearchAppFeatureSource
{
	protected Features mFeaturesOfInterest;

	protected Fields mFieldsOfInterest;

	protected bool mRunningAsProxy;

	protected bool mVerbose;

	public bool Verbose
	{
		set
		{
			mVerbose = value;
		}
	}

	public virtual void Init(ISearchServiceApplication searchApplication, SearchObjectOwner searchObjOwner, bool runningAsProxy, Guid ModelID, bool restrictToLinear)
	{
		mFeaturesOfInterest = new Features();
		mFieldsOfInterest = new Fields();
		if (searchApplication == null || ModelID == Guid.Empty)
		{
			return;
		}
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker searchObjectAccessChecker = new Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker();
		searchObjectAccessChecker.CheckChildFarmRights(searchObjOwner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read, throwException: true);
		Dictionary<int, string> dictionary = new Dictionary<int, string>();
		Dictionary<string, int> dictionary2 = new Dictionary<string, int>();
		List<RankingModel> list = new List<RankingModel>();
		Ranking rankingManager;
		RemoteRanking rankingManager2;
		if (!runningAsProxy)
		{
			Microsoft.Office.Server.Search.RankerTuning.RankingTuner rankingTuner = new Microsoft.Office.Server.Search.RankerTuning.RankingTuner(searchApplication as SearchServiceApplication, searchObjOwner);
			rankingManager = new Ranking(searchApplication as SearchServiceApplication, RankingFilter.Query, searchObjOwner);
			rankingManager2 = null;
			list = rankingTuner.GetAllRankingModels(includeDrafts: true);
			dictionary = rankingTuner.PidToFriendlyNameMap();
			dictionary2 = rankingTuner.FriendlyNameToPidMap();
		}
		else
		{
			Microsoft.Office.Server.Search.RankerTuning.RemoteRankingTuner remoteRankingTuner = new Microsoft.Office.Server.Search.RankerTuning.RemoteRankingTuner(searchApplication as SearchServiceApplicationProxy, searchObjOwner);
			rankingManager2 = new RemoteRanking(searchApplication as SearchServiceApplicationProxy, searchObjOwner, RankingFilter.Query);
			rankingManager = null;
			list = remoteRankingTuner.GetAllRankingModels(includeDrafts: true);
			dictionary = remoteRankingTuner.PidToFriendlyNameMap();
			dictionary2 = remoteRankingTuner.FriendlyNameToPidMap();
		}
		RankingModel rankingModel = list.Find((RankingModel x) => x.ID == ModelID);
		if (rankingModel != null)
		{
			if (!runningAsProxy)
			{
				rankingModel.rankingManager = rankingManager;
			}
			else
			{
				rankingModel.rankingManager = rankingManager2;
			}
			string rankingModelXML = rankingModel.RankingModelXML;
			if (rankingModelXML != null)
			{
				Microsoft.Office.Server.Search.RankerTuning.RankingModelParser rankingModelParser = new Microsoft.Office.Server.Search.RankerTuning.RankingModelParser(rankingModelXML, dictionary2, restrictToLinear);
				List<StaticFeature> staticFeatures = rankingModelParser.TunableStaticFeaturesInModel(dictionary);
				List<DynamicFeature> dynamicFeatures = rankingModelParser.TunableDynamicFeaturesInModel(dictionary);
				mFeaturesOfInterest = searchApplication.SetupRequiredTuningFeatures(searchObjOwner, staticFeatures, dynamicFeatures);
				mFieldsOfInterest = searchApplication.SetupRequiredTuningFields(searchObjOwner, dynamicFeatures);
			}
		}
	}

	internal TermCountFromExtFtrsFeatureSource()
	{
	}

	public virtual Microsoft.Office.Server.Search.RankerTuning.QueryDataFeatures ComputeFeatures(Microsoft.Office.Server.Search.RankerTuning.QueryDataRaw q)
	{
		Microsoft.Office.Server.Search.RankerTuning.QueryDataFeatures queryDataFeatures = new Microsoft.Office.Server.Search.RankerTuning.QueryDataFeatures(q);
		foreach (KeyValuePair<int, Microsoft.Office.Server.Search.RankerTuning.QueryDocData> qDocDatum in q.QDocData)
		{
			Microsoft.Office.Server.Search.RankerTuning.QueryDocData value = qDocDatum.Value;
			queryDataFeatures.QDocData.Add(ComputeTermCountFeatures(q, value));
		}
		return queryDataFeatures;
	}

	public virtual void Reset(Microsoft.Office.Server.Search.RankerTuning.QueryDataRaw qdr)
	{
	}

	internal virtual Microsoft.Office.Server.Search.RankerTuning.QueryDocDataWithCounts ComputeTermCountFeatures(Microsoft.Office.Server.Search.RankerTuning.QueryDataRaw q, Microsoft.Office.Server.Search.RankerTuning.QueryDocData d)
	{
		Microsoft.Office.Server.Search.RankerTuning.QueryDocDataWithCounts queryDocDataWithCounts = new Microsoft.Office.Server.Search.RankerTuning.QueryDocDataWithCounts(q, d);
		queryDocDataWithCounts.DocCounts = new Dictionary<int, Microsoft.Office.Server.Search.RankerTuning.CorpusTerm>();
		queryDocDataWithCounts.Counts = new Dictionary<int, Dictionary<int, double>>();
		Fields fields = q.CoffinData.Fields;
		string numQTermsFeatureName = Microsoft.Office.Server.Search.RankerTuning.RankerTuningUtils.GetNumQTermsFeatureName();
		int num = q.CoffinData.ExtFeatures.OffsetByName(numQTermsFeatureName);
		int num2 = (int)d.ExtFeatureVector[num];
		List<long> list = new List<long>();
		for (int i = 0; i < num2; i++)
		{
			list.Add(0L);
			queryDocDataWithCounts.Counts.Add(i, new Dictionary<int, double>());
		}
		queryDocDataWithCounts.FieldLengths = new Dictionary<int, int>();
		foreach (Field item in fields)
		{
			List<string> documentCountsFeatureNames = Microsoft.Office.Server.Search.RankerTuning.RankerTuningUtils.GetDocumentCountsFeatureNames(item.Name, Microsoft.Office.Server.Search.RankerTuning.RankerTuningConstants.MaxNumQueryTerms);
			List<string> numOccsFeatureNames = Microsoft.Office.Server.Search.RankerTuning.RankerTuningUtils.GetNumOccsFeatureNames(item.Name, Microsoft.Office.Server.Search.RankerTuning.RankerTuningConstants.MaxNumQueryTerms);
			for (int j = 0; j < num2; j++)
			{
				Feature feature = q.CoffinData.ExtFeatures.ByName(documentCountsFeatureNames[j]);
				long num3 = 0L;
				if (feature != null)
				{
					num = q.CoffinData.ExtFeatures.OffsetByID(feature.ID);
					num3 = (long)d.ExtFeatureVector[num];
					if (num3 > list[j])
					{
						list[j] = num3;
					}
				}
				Feature feature2 = q.CoffinData.ExtFeatures.ByName(numOccsFeatureNames[j]);
				int num4 = 0;
				if (feature2 != null)
				{
					num = q.CoffinData.ExtFeatures.OffsetByID(feature2.ID);
					num4 = (int)d.ExtFeatureVector[num];
					queryDocDataWithCounts.Counts[j].Add(item.ID, num4);
				}
			}
			string streamLengthFeatureName = Microsoft.Office.Server.Search.RankerTuning.RankerTuningUtils.GetStreamLengthFeatureName(item.Name);
			if (q.CoffinData.ExtFeatures.Contains(streamLengthFeatureName))
			{
				Feature feature3 = q.CoffinData.ExtFeatures.ByName(streamLengthFeatureName);
				int num5 = 0;
				if (feature3 != null)
				{
					num = q.CoffinData.ExtFeatures.OffsetByID(feature3.ID);
					num5 = (int)d.ExtFeatureVector[num];
					queryDocDataWithCounts.FieldLengths.Add(item.ID, num5);
				}
			}
		}
		for (int k = 0; k < num2; k++)
		{
			if (list[k] == 0)
			{
				list[k] = 1L;
			}
			queryDocDataWithCounts.DocCounts.Add(k, new Microsoft.Office.Server.Search.RankerTuning.CorpusTerm(k.ToString(), 0, list[k]));
		}
		try
		{
			queryDocDataWithCounts.CheckFields(q, verbose: true);
		}
		catch (Microsoft.Office.Server.Search.RankerTuning.FieldLengthTooShortException)
		{
		}
		return queryDocDataWithCounts;
	}

	public virtual Microsoft.Office.Server.Search.RankerTuning.CoffinLiteData GetReducedCoffinData(Microsoft.Office.Server.Search.RankerTuning.CoffinLiteData completeCoffinData)
	{
		Features features = new Features();
		Fields fields = new Fields();
		foreach (Feature extFeature in completeCoffinData.ExtFeatures)
		{
			if (mFeaturesOfInterest.Contains(extFeature.Name))
			{
				features.Add(extFeature);
			}
		}
		foreach (Field field in completeCoffinData.Fields)
		{
			if (mFieldsOfInterest.Contains(field.Name))
			{
				fields.Add(field);
			}
		}
		return new Microsoft.Office.Server.Search.RankerTuning.CoffinLiteData(features, fields, completeCoffinData.Corpus);
	}
}
