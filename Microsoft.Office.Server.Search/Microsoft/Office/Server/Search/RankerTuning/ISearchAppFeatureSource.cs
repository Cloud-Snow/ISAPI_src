using System;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.RankerTuning;

internal interface ISearchAppFeatureSource
{
	bool Verbose { set; }

	void Init(ISearchServiceApplication searchApplication, SearchObjectOwner searchObjOwner, bool runningAsProxy, Guid ModelID, bool restrictToLinear);

	Microsoft.Office.Server.Search.RankerTuning.QueryDataFeatures ComputeFeatures(Microsoft.Office.Server.Search.RankerTuning.QueryDataRaw qdr);

	void Reset(Microsoft.Office.Server.Search.RankerTuning.QueryDataRaw qdr);

	Microsoft.Office.Server.Search.RankerTuning.CoffinLiteData GetReducedCoffinData(Microsoft.Office.Server.Search.RankerTuning.CoffinLiteData completeCoffinData);
}
