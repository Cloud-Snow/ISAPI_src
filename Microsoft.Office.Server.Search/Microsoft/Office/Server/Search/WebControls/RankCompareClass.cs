using System.Collections;

namespace Microsoft.Office.Server.Search.WebControls;

internal sealed class RankCompareClass : IComparer
{
	int IComparer.Compare(object x, object y)
	{
		return Microsoft.Office.Server.Search.WebControls.RankCompare.Compare(x, y);
	}
}
