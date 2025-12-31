using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.RefinementUtilities;

internal class TermDescendantsInfo
{
	public int TotalNumberOfDescendants { get; set; }

	public int TotalNumberOfInheritingDescendants { get; set; }

	public List<Microsoft.Office.Server.Search.RefinementUtilities.TermInfo> DescendantsStoppingInheritance { get; private set; }

	public TermDescendantsInfo()
	{
		DescendantsStoppingInheritance = new List<Microsoft.Office.Server.Search.RefinementUtilities.TermInfo>();
	}
}
