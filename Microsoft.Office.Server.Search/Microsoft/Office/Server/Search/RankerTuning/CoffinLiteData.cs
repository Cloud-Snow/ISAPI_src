namespace Microsoft.Office.Server.Search.RankerTuning;

internal class CoffinLiteData
{
	protected Microsoft.Office.Server.Search.RankerTuning.Corpus mCorpus;

	protected Fields mFields;

	protected Features mExtFeatures;

	internal Microsoft.Office.Server.Search.RankerTuning.Corpus Corpus
	{
		get
		{
			return mCorpus;
		}
		set
		{
			mCorpus = value;
		}
	}

	internal Fields Fields => mFields;

	internal Features ExtFeatures
	{
		get
		{
			return mExtFeatures;
		}
		set
		{
			mExtFeatures = value;
		}
	}

	internal CoffinLiteData()
		: this(null, null)
	{
		mFields = new Fields();
		mExtFeatures = new Features();
	}

	internal CoffinLiteData(Features extFts, Fields fields)
	{
		mExtFeatures = extFts;
		mCorpus = new Microsoft.Office.Server.Search.RankerTuning.Corpus();
		mFields = fields;
	}

	internal CoffinLiteData(Features extFts, Fields fields, Microsoft.Office.Server.Search.RankerTuning.Corpus corpus)
	{
		mExtFeatures = extFts;
		mCorpus = corpus;
		mFields = fields;
	}
}
