using System;
using System.Collections.Generic;
using System.Reflection;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.RankerTuning;

internal class CoffinLiteSplitManager
{
	protected ISearchServiceApplication mSearchApplication;

	protected SearchObjectOwner mSearchObjectOwner;

	protected bool mRunningAsProxy;

	protected Guid mModelId;

	protected int mQuerySetId;

	protected bool mRestrictToLinear;

	protected Microsoft.Office.Server.Search.RankerTuning.RankMetricSource mRankMetricSrc;

	protected Microsoft.Office.Server.Search.RankerTuning.ISearchAppFeatureSource mFeatureSrc;

	protected Microsoft.Office.Server.Search.RankerTuning.CoffinLiteData mCoffinData;

	private int mNumQueriesLoaded;

	protected int[] mGains;

	protected int mNumFolds;

	private int mFoldSplitShift;

	protected Dictionary<int, Microsoft.Office.Server.Search.RankerTuning.SplitSet> mSplitSets = new Dictionary<int, Microsoft.Office.Server.Search.RankerTuning.SplitSet>();

	protected List<Microsoft.Office.Server.Search.RankerTuning.SplitParams> mSplitSpecs;

	protected int[] mDoFolds;

	protected int mMaxNumQueries;

	protected double mZeroRateQuery;

	protected double mZeroRateQDoc;

	internal ISearchServiceApplication SearchApplication => mSearchApplication;

	internal SearchObjectOwner SearchObjectOwner => mSearchObjectOwner;

	internal bool RunningAsProxy => mRunningAsProxy;

	internal Guid ModelId => mModelId;

	internal int QuerySetId => mQuerySetId;

	internal bool RestrictToLinear => mRestrictToLinear;

	internal Microsoft.Office.Server.Search.RankerTuning.RankMetricSource RnkMetricSrc => mRankMetricSrc;

	internal Microsoft.Office.Server.Search.RankerTuning.ISearchAppFeatureSource FeatureSrc => mFeatureSrc;

	internal Microsoft.Office.Server.Search.RankerTuning.CoffinLiteData CoffinData => mCoffinData;

	internal int NumQueriesLoaded => mNumQueriesLoaded;

	internal int NumFolds => mNumFolds;

	internal int[] Gains => mGains;

	internal bool DoFold(int foldID)
	{
		int[] array = mDoFolds;
		foreach (int num in array)
		{
			if (foldID == num)
			{
				return true;
			}
		}
		return false;
	}

	public CoffinLiteSplitManager(ISearchServiceApplication searchApp, SearchObjectOwner searchObjOwner, bool runningAsProxy, Guid modelID, bool restrictToLinear, int querySetId, int maxNumQueries, int maxNumRandoms, double zeroRateQuery = 0.0, double zeroRateQDoc = 0.0)
	{
		mSearchApplication = searchApp;
		mRunningAsProxy = runningAsProxy;
		Init(searchObjOwner, modelID, restrictToLinear, querySetId, maxNumQueries, maxNumRandoms, zeroRateQuery, zeroRateQDoc);
	}

	protected void Init(SearchObjectOwner searchObjOwner, Guid modelID, bool restrictToLinear, int querySetId, int maxNumQueries, int maxNumRandoms, double zeroRateQuery, double zeroRateQDoc)
	{
		mSearchObjectOwner = searchObjOwner;
		Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker searchObjectAccessChecker = new Microsoft.Office.Server.Search.Administration.SearchObjectAccessChecker();
		searchObjectAccessChecker.CheckChildFarmRights(mSearchObjectOwner, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read, throwException: true);
		mModelId = modelID;
		mRestrictToLinear = restrictToLinear;
		mQuerySetId = querySetId;
		mMaxNumQueries = maxNumQueries;
		mZeroRateQuery = zeroRateQuery;
		mZeroRateQDoc = zeroRateQDoc;
		mSplitSpecs = new List<Microsoft.Office.Server.Search.RankerTuning.SplitParams>();
		mSplitSpecs.Add(new Microsoft.Office.Server.Search.RankerTuning.SplitParams(0, mMaxNumQueries));
		mNumFolds = 1;
		mDoFolds = new int[1];
		mDoFolds[0] = 0;
		mFoldSplitShift = 0;
		mGains = Microsoft.Office.Server.Search.RankerTuning.RankerTuningConstants.DefaultGainsVector;
		mSplitSets[0] = new Microsoft.Office.Server.Search.RankerTuning.SplitSet("Train", 0, 0, 1, maxNumRandoms);
		mRankMetricSrc = new Microsoft.Office.Server.Search.RankerTuning.RankMetricSource(0, Microsoft.Office.Server.Search.RankerTuning.RankerTuningConstants.DefaultGainsVector, Microsoft.Office.Server.Search.RankerTuning.RankerTuningConstants.DefaultRankCoefficients, 10);
		mFeatureSrc = new Microsoft.Office.Server.Search.RankerTuning.TermCountFromExtFtrsFeatureSource();
		mFeatureSrc.Init(mSearchApplication, mSearchObjectOwner, mRunningAsProxy, mModelId, mRestrictToLinear);
		Microsoft.Office.Server.Search.RankerTuning.CoffinLiteQuerySet coffinLiteQuerySet = new Microsoft.Office.Server.Search.RankerTuning.CoffinLiteQuerySet(mSearchApplication, mSearchObjectOwner, mRunningAsProxy, mModelId, mQuerySetId, mFeatureSrc, mZeroRateQuery, mZeroRateQDoc);
		mCoffinData = mFeatureSrc.GetReducedCoffinData(coffinLiteQuerySet.CoffinData);
	}

	protected List<Microsoft.Office.Server.Search.RankerTuning.QueryDataFeatures> LoadSplits(Microsoft.Office.Server.Search.RankerTuning.ISearchAppFeatureSource ifs, Microsoft.Office.Server.Search.RankerTuning.SplitSet splitSet, int foldID)
	{
		List<Microsoft.Office.Server.Search.RankerTuning.QueryDataFeatures> list = new List<Microsoft.Office.Server.Search.RankerTuning.QueryDataFeatures>();
		for (int i = 0; i < splitSet.NumSplits; i++)
		{
			int index = (splitSet.StartSplit + i + foldID * mFoldSplitShift) % mSplitSpecs.Count;
			list.AddRange(LoadSplit(ifs, mSplitSpecs[index], splitSet));
		}
		return list;
	}

	protected List<Microsoft.Office.Server.Search.RankerTuning.QueryDataFeatures> LoadSplit(Microsoft.Office.Server.Search.RankerTuning.ISearchAppFeatureSource ifs, Microsoft.Office.Server.Search.RankerTuning.SplitParams sps, Microsoft.Office.Server.Search.RankerTuning.SplitSet splitSet)
	{
		List<Microsoft.Office.Server.Search.RankerTuning.QueryDataFeatures> list = new List<Microsoft.Office.Server.Search.RankerTuning.QueryDataFeatures>();
		int num = 0;
		Microsoft.Office.Server.Search.RankerTuning.CoffinLiteQuerySet coffinLiteQuerySet = new Microsoft.Office.Server.Search.RankerTuning.CoffinLiteQuerySet(mSearchApplication, mSearchObjectOwner, mRunningAsProxy, mModelId, mQuerySetId, ifs, mZeroRateQuery, mZeroRateQDoc);
		num = 0;
		foreach (Microsoft.Office.Server.Search.RankerTuning.QueryData item in coffinLiteQuerySet)
		{
			if (ifs != null && item.OK && mRankMetricSrc.MaxGain(item) != 0)
			{
				list.Add((Microsoft.Office.Server.Search.RankerTuning.QueryDataFeatures)item);
				num++;
				mNumQueriesLoaded++;
			}
			if (num >= mMaxNumQueries)
			{
				break;
			}
		}
		if (splitSet.MaxNumRandoms >= 0)
		{
			SubsampleRandoms(list, splitSet.MaxNumRandoms);
		}
		return list;
	}

	internal void SubsampleRandoms(List<Microsoft.Office.Server.Search.RankerTuning.QueryDataFeatures> queryChunks, int maxNumRandoms)
	{
		for (int i = 0; i < queryChunks.Count; i++)
		{
			Dictionary<int, TuningJudgementLabels> judgementsByDocID = queryChunks[i].JudgementsByDocID;
			int num = 0;
			List<int> list = new List<int>();
			List<double> list2 = new List<double>();
			Random random = new Random(0);
			foreach (KeyValuePair<int, TuningJudgementLabels> item in judgementsByDocID)
			{
				if (item.Value == TuningJudgementLabels.Unjudged)
				{
					num++;
					list.Add(item.Key);
					list2.Add(random.NextDouble());
				}
			}
			if (num <= maxNumRandoms)
			{
				continue;
			}
			int[] array = list.ToArray();
			double[] keys = list2.ToArray();
			Array.Sort(keys, array);
			List<long> list3 = new List<long>();
			for (int j = 0; j < maxNumRandoms; j++)
			{
				list3.Add(array[j]);
			}
			List<Microsoft.Office.Server.Search.RankerTuning.QueryDocData> list4 = new List<Microsoft.Office.Server.Search.RankerTuning.QueryDocData>();
			for (int k = 0; k < queryChunks[i].QDocData.Count; k++)
			{
				Microsoft.Office.Server.Search.RankerTuning.QueryDocData queryDocData = queryChunks[i].QDocData[k];
				if ((judgementsByDocID[queryDocData.DocID] != TuningJudgementLabels.Unjudged && judgementsByDocID[queryDocData.DocID] != TuningJudgementLabels.BrokenLink) || list3.Contains(queryDocData.DocID))
				{
					list4.Add(queryDocData);
				}
			}
			queryChunks[i].QDocData = list4;
		}
	}

	internal Dictionary<int, Microsoft.Office.Server.Search.RankerTuning.SplitSet> GetTVTQSets(int foldID)
	{
		foreach (Microsoft.Office.Server.Search.RankerTuning.SplitSet value in mSplitSets.Values)
		{
			value.QueryDataFeatures = LoadSplits(mFeatureSrc, value, foldID);
		}
		return mSplitSets;
	}

	internal Microsoft.Office.Server.Search.RankerTuning.ISearchAppFeatureSource CreateFeatureSrcByReflection()
	{
		string typeName = "Microsoft.Office.Server.Search.RankerTuning.TermCountFromExtFtrsFeatureSource,Microsoft.Office.Server.Search";
		Type type = Type.GetType(typeName, throwOnError: true);
		ConstructorInfo constructor = type.GetConstructor(Type.EmptyTypes);
		Microsoft.Office.Server.Search.RankerTuning.ISearchAppFeatureSource searchAppFeatureSource = (Microsoft.Office.Server.Search.RankerTuning.ISearchAppFeatureSource)constructor.Invoke(null);
		searchAppFeatureSource.Init(mSearchApplication, mSearchObjectOwner, mRunningAsProxy, mModelId, mRestrictToLinear);
		return searchAppFeatureSource;
	}
}
