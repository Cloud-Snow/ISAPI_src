using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class EditRelevanceSettings : SearchObjectAdminPageBase, Microsoft.Office.Server.Search.Internal.UI.IEditRelevanceSettings
{
	protected Literal pageTitle;

	protected Literal pageHeader;

	protected InputFormTextBox level1Pages;

	protected InputFormCustomValidator level1PagesError;

	protected InputFormTextBox level2Pages;

	protected InputFormCustomValidator level2PagesError;

	protected InputFormTextBox level3Pages;

	protected InputFormCustomValidator level3PagesError;

	protected InputFormTextBox demotedSites;

	protected InputFormCustomValidator demotedSitesError;

	protected InputFormCheckBox refreshNow;

	protected InputFormCustomValidator refreshNowError;

	protected InputFormLabel analyticsStatus;

	private Microsoft.Office.Server.Search.Internal.UI.EditRelevanceSettingsHelper helper;

	Literal Microsoft.Office.Server.Search.Internal.UI.IEditRelevanceSettings.PageTitle => pageTitle;

	Literal Microsoft.Office.Server.Search.Internal.UI.IEditRelevanceSettings.PageHeader => pageHeader;

	InputFormTextBox Microsoft.Office.Server.Search.Internal.UI.IEditRelevanceSettings.Level1Pages => level1Pages;

	InputFormCustomValidator Microsoft.Office.Server.Search.Internal.UI.IEditRelevanceSettings.Level1PagesError => level1PagesError;

	InputFormTextBox Microsoft.Office.Server.Search.Internal.UI.IEditRelevanceSettings.Level2Pages => level2Pages;

	InputFormCustomValidator Microsoft.Office.Server.Search.Internal.UI.IEditRelevanceSettings.Level2PagesError => level2PagesError;

	InputFormTextBox Microsoft.Office.Server.Search.Internal.UI.IEditRelevanceSettings.Level3Pages => level3Pages;

	InputFormCustomValidator Microsoft.Office.Server.Search.Internal.UI.IEditRelevanceSettings.Level3PagesError => level3PagesError;

	InputFormTextBox Microsoft.Office.Server.Search.Internal.UI.IEditRelevanceSettings.DemotedSites => demotedSites;

	InputFormCustomValidator Microsoft.Office.Server.Search.Internal.UI.IEditRelevanceSettings.DemotedSitesError => demotedSitesError;

	InputFormCheckBox Microsoft.Office.Server.Search.Internal.UI.IEditRelevanceSettings.RefreshNow => refreshNow;

	InputFormCustomValidator Microsoft.Office.Server.Search.Internal.UI.IEditRelevanceSettings.RefreshNowError => refreshNowError;

	InputFormLabel Microsoft.Office.Server.Search.Internal.UI.IEditRelevanceSettings.AnalyticsStatus => analyticsStatus;

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		SearchServiceApplicationProxy searchServiceApplicationProxy = (SearchServiceApplicationProxy)_SearchApplication;
		RankingManager ranking = new RemoteRanking(searchServiceApplicationProxy, _PageOwner, RankingFilter.Administration);
		helper = new Microsoft.Office.Server.Search.Internal.UI.EditRelevanceSettingsHelper(ranking, this, searchServiceApplicationProxy.Name, fCentralAdmin: false);
		refreshNow.Visible = false;
		refreshNow.Checked = false;
		analyticsStatus.Visible = false;
		if (!base.IsPostBack)
		{
			helper.LoadSettings();
		}
	}

	protected void OnClickOK(object sender, EventArgs e)
	{
		if (Page.IsValid && helper.SaveSettings())
		{
			Redirect("searchadmin/TA_searchadministration.aspx");
		}
	}

	protected void OnClickCancel(object sender, EventArgs e)
	{
		Redirect("searchadmin/TA_searchadministration.aspx");
	}

	public void Redirect(string url)
	{
		SPUtility.Redirect(url, SPRedirectFlags.RelativeToLayoutsPage, HttpContext.Current);
	}
}
