using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.Internal.UI.Central;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ExportQuerySuggestionPhrases : SearchApplicationAdminPageBase
{
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		RankingManager rankingManager = new Ranking(GetCurrentSearchApplication(cached: false), RankingFilter.Administration, new SearchObjectOwner(Guid.Empty, Guid.Empty, Guid.Empty, Guid.Empty));
		Microsoft.Office.Server.Search.Internal.UI.ExportQuerySuggestionPhrasesHelper exportQuerySuggestionPhrasesHelper = new Microsoft.Office.Server.Search.Internal.UI.ExportQuerySuggestionPhrasesHelper(rankingManager);
		exportQuerySuggestionPhrasesHelper.DoExport(Page.Request, Page.Response);
	}
}
