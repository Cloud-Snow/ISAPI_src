using System;
using System.Collections.Generic;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.RankerTuning;

internal class ConstantFeatureIdentifier : Microsoft.Office.Server.Search.RankerTuning.FeatureSelector
{
	internal ConstantFeatureIdentifier(ISearchServiceApplication searchApp, SearchObjectOwner searchObjOwner, bool runningAsProxy, Guid ModelID, bool restrictToLinear, int QuerySetId)
		: base(searchApp, searchObjOwner, runningAsProxy, ModelID, restrictToLinear, QuerySetId)
	{
		mHigherIsBetter = true;
	}

	private bool FeatureToGetSpecialTreatment(Feature feature)
	{
		string name = feature.Name;
		if (name.StartsWith(Microsoft.Office.Server.Search.RankerTuning.RankerTuningConstants.DocCountsFeatureNamePrefix, StringComparison.InvariantCulture) || name.StartsWith(Microsoft.Office.Server.Search.RankerTuning.RankerTuningConstants.StreamLengthFeatureNamePrefix, StringComparison.InvariantCulture) || name.StartsWith(Microsoft.Office.Server.Search.RankerTuning.RankerTuningConstants.NumDocsFeatureName, StringComparison.InvariantCulture) || name.StartsWith(Microsoft.Office.Server.Search.RankerTuning.RankerTuningConstants.AVDLFeatureName, StringComparison.InvariantCulture))
		{
			return true;
		}
		return false;
	}

	protected bool FeatureIsConstantForAllTheseQDocs(Microsoft.Office.Server.Search.RankerTuning.QueryDataFeatures qdf, int featureID)
	{
		if (qdf.QDocData.Count == 0 || !qdf.CoffinData.ExtFeatures.ContainsID(featureID))
		{
			return true;
		}
		int num = qdf.CoffinData.ExtFeatures.OffsetByID(featureID);
		double num2 = qdf.QDocData[0].ExtFeatureVector[num];
		for (int i = 1; i < qdf.QDocData.Count; i++)
		{
			Microsoft.Office.Server.Search.RankerTuning.QueryDocData queryDocData = qdf.QDocData[i];
			double[] extFeatureVector = queryDocData.ExtFeatureVector;
			double num3 = extFeatureVector[num];
			if (Math.Abs(num2 - num3) > 0.0001)
			{
				return false;
			}
		}
		return true;
	}

	internal override Dictionary<int, double> Calculate()
	{
		HashSet<int> hashSet = new HashSet<int>();
		foreach (Feature extFeature in base.CoffinData.ExtFeatures)
		{
			hashSet.Add(extFeature.ID);
		}
		using (Microsoft.Office.Server.Search.RankerTuning.CoffinLiteQuerySet coffinLiteQuerySet = new Microsoft.Office.Server.Search.RankerTuning.CoffinLiteQuerySet(mSearchApplication, mSearchObjectOwner, mRunningAsProxy, mModelId, mQuerySetId, mFeatureSrc))
		{
			foreach (Microsoft.Office.Server.Search.RankerTuning.QueryData item in coffinLiteQuerySet)
			{
				Microsoft.Office.Server.Search.RankerTuning.QueryDataFeatures queryDataFeatures = (Microsoft.Office.Server.Search.RankerTuning.QueryDataFeatures)item;
				if (queryDataFeatures.QDocData.Count == 0)
				{
					continue;
				}
				foreach (Feature extFeature2 in item.CoffinData.ExtFeatures)
				{
					if (!FeatureToGetSpecialTreatment(extFeature2))
					{
						int iD = extFeature2.ID;
						if (hashSet.Contains(iD) && !FeatureIsConstantForAllTheseQDocs(queryDataFeatures, iD))
						{
							hashSet.Remove(iD);
						}
					}
				}
			}
		}
		Dictionary<int, double> dictionary = new Dictionary<int, double>();
		foreach (Feature extFeature3 in base.CoffinData.ExtFeatures)
		{
			int iD2 = extFeature3.ID;
			if (FeatureToGetSpecialTreatment(extFeature3))
			{
				dictionary.Add(iD2, 1.0);
			}
			else if (hashSet.Contains(iD2))
			{
				dictionary.Add(iD2, 0.0);
			}
			else
			{
				dictionary.Add(iD2, 1.0);
			}
		}
		return dictionary;
	}
}
