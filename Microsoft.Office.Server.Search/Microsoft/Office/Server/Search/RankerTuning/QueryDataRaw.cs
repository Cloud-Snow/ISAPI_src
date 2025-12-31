using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.RankerTuning;

internal class QueryDataRaw : Microsoft.Office.Server.Search.RankerTuning.QueryData
{
	protected Dictionary<int, Microsoft.Office.Server.Search.RankerTuning.QueryDocData> mQDocData;

	internal Dictionary<int, Microsoft.Office.Server.Search.RankerTuning.QueryDocData> QDocData
	{
		get
		{
			return mQDocData;
		}
		set
		{
			mQDocData = value;
		}
	}

	internal QueryDataRaw(Microsoft.Office.Server.Search.RankerTuning.CoffinLiteData coffinData, TuningQuery tq)
		: base(coffinData, tq)
	{
		mQDocData = new Dictionary<int, Microsoft.Office.Server.Search.RankerTuning.QueryDocData>();
	}
}
