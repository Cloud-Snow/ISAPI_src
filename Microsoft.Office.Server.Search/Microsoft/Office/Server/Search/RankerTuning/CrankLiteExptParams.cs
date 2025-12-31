using System;
using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.RankerTuning;

internal class CrankLiteExptParams
{
	protected List<Microsoft.Office.Server.Search.RankerTuning.RunParameters> mRunParams;

	internal List<Microsoft.Office.Server.Search.RankerTuning.RunParameters> RunParams => mRunParams;

	internal CrankLiteExptParams()
	{
		mRunParams = new List<Microsoft.Office.Server.Search.RankerTuning.RunParameters>();
	}

	internal void CheckRankerXmlSyntax()
	{
		throw new NotImplementedException();
	}
}
