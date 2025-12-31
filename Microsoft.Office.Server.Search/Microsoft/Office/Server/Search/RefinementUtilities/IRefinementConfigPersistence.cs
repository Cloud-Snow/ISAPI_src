using Microsoft.SharePoint.Taxonomy;

namespace Microsoft.Office.Server.Search.RefinementUtilities;

internal interface IRefinementConfigPersistence
{
	Microsoft.Office.Server.Search.RefinementUtilities.TermRefinementConfig GetTermRefinementConfig(Term term);

	void SaveTermRefinementConfig(Term term, Microsoft.Office.Server.Search.RefinementUtilities.RefinementConfiguration refinementConfiguration);

	Microsoft.Office.Server.Search.RefinementUtilities.TermDescendantsInfo GetDescendantsInfo(Term term);
}
