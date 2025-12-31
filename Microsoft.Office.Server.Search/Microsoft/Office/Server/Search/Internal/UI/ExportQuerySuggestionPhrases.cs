using System;
using System.Security.Permissions;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ExportQuerySuggestionPhrases : SearchObjectAdminPageBase
{
	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		RankingManager rankingManager = new RemoteRanking((SearchServiceApplicationProxy)_SearchApplication, _PageOwner, RankingFilter.Administration);
		Microsoft.Office.Server.Search.Internal.UI.ExportQuerySuggestionPhrasesHelper exportQuerySuggestionPhrasesHelper = new Microsoft.Office.Server.Search.Internal.UI.ExportQuerySuggestionPhrasesHelper(rankingManager);
		exportQuerySuggestionPhrasesHelper.DoExport(Page.Request, Page.Response);
	}
}
