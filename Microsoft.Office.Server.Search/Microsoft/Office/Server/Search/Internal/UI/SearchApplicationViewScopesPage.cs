using System;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SearchApplicationViewScopesPage : SearchApplicationScopesPageBase, IPostBackEventHandler
{
	protected Literal pageTitle;

	protected Literal pageHeader;

	protected PageLevelError pageLevelError;

	protected Microsoft.SharePoint.WebControls.ToolBar PagingToolBar;

	protected SPGridViewPager Pager;

	protected Microsoft.SharePoint.WebControls.ToolBarButton newScopeButton;

	protected Microsoft.SharePoint.WebControls.ToolBarButton refreshButton;

	protected SPGridView gridViewListScopes;

	private void Page_Load(object sender, EventArgs e)
	{
		try
		{
			string text = SPHttpUtility.HtmlEncode(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ViewScopes_Central_PageTitle_Text), new object[1] { base.CurrentSearchApplication.Name }));
			pageTitle.Text = text;
			pageHeader.Text = text;
			SPWeb rootWeb = SPContext.Current.Site.RootWeb;
			if (rootWeb != null && rootWeb.AllProperties.Contains("SRCH_ENH_FTR_SCOPE") && (int)rootWeb.AllProperties["SRCH_ENH_FTR_SCOPE"] == 0)
			{
				pageLevelError.EncodedErrorText = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Scopes_Error_EnhancedSrch_Disabled);
				return;
			}
			newScopeButton.NavigateUrl = SearchApplicationAdminPageBase.FormatPageUrl("scope.aspx", base.CurrentSearchApplication);
			newScopeButton.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ViewScopes_Toolbar_NewScope_Text);
			newScopeButton.ToolTip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ViewScopes_Toolbar_NewScope_ToolTip);
			newScopeButton.Visible = false;
			refreshButton.NavigateUrl = SPUtility.OriginalServerRelativeRequestUrl;
			refreshButton.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ViewScopes_Toolbar_Refresh_Text);
			refreshButton.ToolTip = refreshButton.Text;
		}
		catch (UnauthorizedAccessException ex)
		{
			SPUtility.HandleAccessDenied(ex);
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		Microsoft.Office.Server.Search.Administration.ScopesUtilities.AddScriptToPage(Page, this);
		InitializeGridView(isPostBack: false);
	}

	private void PageIndexChanging(object sender, GridViewPageEventArgs e)
	{
		gridViewListScopes.PageIndex = e.NewPageIndex;
		gridViewListScopes.DataBind();
		gridViewListScopes.PageIndex = e.NewPageIndex;
	}

	private void InitializeGridView(bool isPostBack)
	{
		gridViewListScopes.AutoGenerateColumns = false;
		gridViewListScopes.AllowSorting = false;
		gridViewListScopes.AllowGrouping = true;
		gridViewListScopes.EnableViewState = false;
		gridViewListScopes.PagerSettings.Mode = PagerButtons.Numeric;
		gridViewListScopes.PagerSettings.PageButtonCount = 10;
		gridViewListScopes.PageIndexChanging += PageIndexChanging;
		gridViewListScopes.EmptyDataText = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ViewScopes_EmptyDataText));
		if (!isPostBack)
		{
			DataTable dataTable = Microsoft.Office.Server.Search.Administration.ScopesUtilities.CreateScopesDataTable(bSiteAdmin: false);
			Microsoft.Office.Server.Search.Administration.ScopesUtilities.GetListScopes(dataTable, base.ScopesManager, base.CurrentSearchApplication);
			gridViewListScopes.DataSource = dataTable;
			gridViewListScopes.DataBind();
			gridViewListScopes.DataBoundHasBeenRaised = true;
			if (PagingToolBar != null && Pager != null)
			{
				Pager.Visible = gridViewListScopes != null && (gridViewListScopes.PageIndex > 0 || gridViewListScopes.PageIndex < gridViewListScopes.PageCount - 1);
			}
		}
	}

	void IPostBackEventHandler.RaisePostBackEvent(string eventArgument)
	{
		Microsoft.Office.Server.Search.Administration.ScopesUtilities.ProcessCallBackEvents(eventArgument, base.ScopesManager);
		SPUtility.Redirect(SPUtility.OriginalServerRelativeRequestUrl, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
	}
}
