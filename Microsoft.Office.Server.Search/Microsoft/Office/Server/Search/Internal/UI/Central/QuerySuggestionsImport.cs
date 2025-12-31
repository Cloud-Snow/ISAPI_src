using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;

namespace Microsoft.Office.Server.Search.Internal.UI.Central;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class QuerySuggestionsImport : SearchApplicationAdminPageBase, Microsoft.Office.Server.Search.Internal.UI.IQuerySuggestionImport
{
	protected HtmlInputFile importFile;

	protected CustomValidator querySuggestionImportFileValidator;

	protected Literal pageHeader;

	protected Literal pageTitle;

	protected Literal importFileLabel;

	protected Button btnOk;

	protected Button btnCancel;

	private Microsoft.Office.Server.Search.Internal.UI.QuerySuggestionsImportHelper helper;

	private RankingManager ranking;

	HtmlInputFile Microsoft.Office.Server.Search.Internal.UI.IQuerySuggestionImport.ImportFile => importFile;

	CustomValidator Microsoft.Office.Server.Search.Internal.UI.IQuerySuggestionImport.QuerySuggestionImportFileValidator => querySuggestionImportFileValidator;

	Literal Microsoft.Office.Server.Search.Internal.UI.IQuerySuggestionImport.PageHeader => pageHeader;

	Literal Microsoft.Office.Server.Search.Internal.UI.IQuerySuggestionImport.PageTitle => pageTitle;

	Literal Microsoft.Office.Server.Search.Internal.UI.IQuerySuggestionImport.ImportFileLabel => importFileLabel;

	HttpRequest Microsoft.Office.Server.Search.Internal.UI.IQuerySuggestionImport.Request => Page.Request;

	Button Microsoft.Office.Server.Search.Internal.UI.IQuerySuggestionImport.BtnOk => btnOk;

	Button Microsoft.Office.Server.Search.Internal.UI.IQuerySuggestionImport.BtnCancel => btnCancel;

	string Microsoft.Office.Server.Search.Internal.UI.IQuerySuggestionImport.PageLevelParam => string.Empty;

	SearchObjectLevel Microsoft.Office.Server.Search.Internal.UI.IQuerySuggestionImport.PageLevel => SearchObjectLevel.Ssa;

	string Microsoft.Office.Server.Search.Internal.UI.IQuerySuggestionImport.FormatPageUrl(string url)
	{
		return FormatPageUrlWithSSAId(url);
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		ranking = new Ranking(GetCurrentSearchApplication(cached: false), RankingFilter.Administration, new SearchObjectOwner(Guid.Empty, Guid.Empty, Guid.Empty, Guid.Empty));
		helper = new Microsoft.Office.Server.Search.Internal.UI.QuerySuggestionsImportHelper(ranking, this);
		helper.LoadSettings();
	}

	protected void btnOk_Click(object sender, EventArgs args)
	{
		helper.ImportFile();
	}

	protected void btnCancel_Click(object sender, EventArgs e)
	{
		helper.Redirect();
	}
}
