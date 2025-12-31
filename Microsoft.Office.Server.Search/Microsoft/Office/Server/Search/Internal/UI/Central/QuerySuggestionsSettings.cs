using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI.Central;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class QuerySuggestionsSettings : SearchApplicationAdminPageBase, Microsoft.Office.Server.Search.Internal.UI.IQuerySuggestionsSettings
{
	internal const string InternalNameAlwaysSuggestTypeName = "alwayssuggest";

	internal const string InternalNameBlockListTypeName = "blocklist";

	protected InputFormCheckBox checkBoxQuerySuggest;

	protected DropDownList language;

	protected HyperLink importAlwaysSuggestPhrases;

	protected HyperLink exportAlwaysSuggestPhrases;

	protected HyperLink importBlockListPhrases;

	protected HyperLink exportBlockListPhrases;

	protected Button btnSave;

	protected Button btnCancel;

	private Microsoft.Office.Server.Search.Internal.UI.QuerySuggestionsSettingsHelper helper;

	private RankingManager ranking;

	InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IQuerySuggestionsSettings.CheckBoxQuerySuggest => checkBoxQuerySuggest;

	DropDownList Microsoft.Office.Server.Search.Internal.UI.IQuerySuggestionsSettings.Language => language;

	HyperLink Microsoft.Office.Server.Search.Internal.UI.IQuerySuggestionsSettings.ImportAlwaysSuggestPhrases => importAlwaysSuggestPhrases;

	HyperLink Microsoft.Office.Server.Search.Internal.UI.IQuerySuggestionsSettings.ExportAlwaysSuggestPhrases => exportAlwaysSuggestPhrases;

	HyperLink Microsoft.Office.Server.Search.Internal.UI.IQuerySuggestionsSettings.ImportBlockListPhrases => importBlockListPhrases;

	HyperLink Microsoft.Office.Server.Search.Internal.UI.IQuerySuggestionsSettings.ExportBlockListPhrases => exportBlockListPhrases;

	Button Microsoft.Office.Server.Search.Internal.UI.IQuerySuggestionsSettings.BtnCancel => btnCancel;

	Button Microsoft.Office.Server.Search.Internal.UI.IQuerySuggestionsSettings.BtnSave => btnSave;

	string Microsoft.Office.Server.Search.Internal.UI.IQuerySuggestionsSettings.PageLevelParam => string.Empty;

	string Microsoft.Office.Server.Search.Internal.UI.IQuerySuggestionsSettings.FormatPageUrl(string urlPath, string urlParameters)
	{
		return FormatPageUrlWithSSAId(urlPath) + "&" + urlParameters;
	}

	protected override void OnLoad(EventArgs e)
	{
		if (Page.IsPostBack)
		{
			SPUtility.ValidateFormDigest();
		}
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(checkBoxQuerySuggest, "checkBoxQuerySuggest");
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(importAlwaysSuggestPhrases, "importAlwaysSuggestPhrases");
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(exportAlwaysSuggestPhrases, "exportAlwaysSuggestPhrases");
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(importBlockListPhrases, "importBlockListPhrases");
		Microsoft.Office.Server.Search.DataVerification.ThrowIfNull(exportBlockListPhrases, "exportBlockListPhrases");
		SearchServiceApplication searchApplication = GetCurrentSearchApplication(cached: false);
		ranking = new Ranking(searchApplication, RankingFilter.Administration, new SearchObjectOwner(Guid.Empty, Guid.Empty, Guid.Empty, Guid.Empty));
		helper = new Microsoft.Office.Server.Search.Internal.UI.QuerySuggestionsSettingsHelper(this, ranking);
		if (!base.IsPostBack)
		{
			helper.LoadSettings();
		}
		base.OnLoad(e);
	}

	protected void btnSave_Click(object sender, EventArgs e)
	{
		helper.Save();
		Redirect();
	}

	protected void btnCancel_Click(object sender, EventArgs e)
	{
		Redirect();
	}

	protected void Language_SelectedIndexChanged(object sender, EventArgs e)
	{
		helper.ChangeLanguage();
		Page.SetFocus(language);
	}

	private void Redirect()
	{
		SPUtility.Redirect(FormatPageUrlWithSSAId("/searchadministration.aspx"), SPRedirectFlags.Static, HttpContext.Current);
	}
}
