using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.RankerTuning;

internal class QueryDataFeatures : Microsoft.Office.Server.Search.RankerTuning.QueryData
{
	internal List<Microsoft.Office.Server.Search.RankerTuning.QueryDocData> QDocData;

	internal QueryDataFeatures(Microsoft.Office.Server.Search.RankerTuning.QueryData qd)
		: base(qd)
	{
		QDocData = new List<Microsoft.Office.Server.Search.RankerTuning.QueryDocData>();
	}
}
