using System;
using System.Data;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ViewScopesPage : ScopesPageBase, IPostBackEventHandler
{
	protected Literal pageTitle;

	protected Literal pageHeader;

	protected PageLevelError pageLevelError;

	protected BreadcrumbSection breadcrumbs;

	protected Microsoft.SharePoint.WebControls.ToolBar PagingToolBar;

	protected SPGridViewPager Pager;

	protected Microsoft.SharePoint.WebControls.ToolBarButton newScopeButton;

	protected Microsoft.SharePoint.WebControls.ToolBarButton refreshButton;

	protected Microsoft.SharePoint.WebControls.ToolBarButton listDisplayGroupLink;

	protected SPGridView gridViewListScopes;

	private bool fSiteSettingsUpgraded;

	private void Page_Load(object sender, EventArgs e)
	{
		try
		{
			if (SPContext.Current != null)
			{
				Microsoft.Office.Server.Search.Query.UserVerification.ThrowIfNotSiteAuditor(SPContext.Current.Site);
			}
			string text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ViewScopes_PageTitle_Text));
			pageTitle.Text = text;
			pageHeader.Text = text;
			AddBreadcrumbs(breadcrumbs, ScopesPageType.ViewScopes, 0);
			SPWeb rootWeb = SPContext.Current.Site.RootWeb;
			SiteSettings siteSettings = new SiteSettings(SPContext.Current.Site);
			if (siteSettings.GetUpgradeStatus() == SiteSettingsUpgradeStatus.UpgradeComplete)
			{
				fSiteSettingsUpgraded = true;
			}
			if (rootWeb != null && rootWeb.AllProperties.Contains("SRCH_ENH_FTR_SCOPE") && (int)rootWeb.AllProperties["SRCH_ENH_FTR_SCOPE"] == 0)
			{
				pageLevelError.EncodedErrorText = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Scopes_Error_EnhancedSrch_Disabled);
				return;
			}
			newScopeButton.NavigateUrl = "scope.aspx";
			newScopeButton.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ViewScopes_Toolbar_NewScope_Text);
			newScopeButton.ToolTip = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ViewScopes_Toolbar_NewScope_ToolTip);
			if (fSiteSettingsUpgraded)
			{
				newScopeButton.Visible = false;
			}
			refreshButton.NavigateUrl = SPUtility.OriginalServerRelativeRequestUrl;
			refreshButton.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ViewScopes_Toolbar_Refresh_Text);
			refreshButton.ToolTip = refreshButton.Text;
			listDisplayGroupLink.NavigateUrl = "listdisplaygroups.aspx";
			listDisplayGroupLink.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ViewScopes_Toolbar_DisplayGroups_Text);
			if (fSiteSettingsUpgraded)
			{
				listDisplayGroupLink.Visible = false;
			}
			if (SPContext.Current.Site.WebApplication is SPAdministrationWebApplication)
			{
				DisplayError(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdmin_AdminSite_Warning_Text), canRetry: false);
			}
		}
		catch (UnauthorizedAccessException ex)
		{
			SPUtility.HandleAccessDenied(ex);
		}
	}

	private void DisplayError(string message, bool canRetry)
	{
		pageLevelError.ErrorText = message;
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
			Microsoft.Office.Server.Search.Administration.ScopesUtilities.EnsureConsumer(base.ScopesManager);
			DataTable dataTable = Microsoft.Office.Server.Search.Administration.ScopesUtilities.CreateScopesDataTable(bSiteAdmin: false);
			Microsoft.Office.Server.Search.Administration.ScopesUtilities.GetListSiteAdminScopes(dataTable, base.ScopesManager, fSiteSettingsUpgraded);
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
