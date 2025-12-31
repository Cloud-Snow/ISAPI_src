using System;
using System.Data;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ListDisplayGroups : ScopesPageBase, IPostBackEventHandler
{
	protected Literal pageTitle;

	protected Literal pageHeader;

	protected PageLevelError pageLevelError;

	protected BreadcrumbSection breadcrumbs;

	protected Microsoft.SharePoint.WebControls.ToolBar PagingToolBar;

	protected SPGridViewPager Pager;

	protected Microsoft.SharePoint.WebControls.ToolBarButton newDisplayGroupButton;

	protected Microsoft.SharePoint.WebControls.ToolBarButton refreshButton;

	protected Microsoft.SharePoint.WebControls.ToolBarButton viewScopes;

	protected SPGridView gridViewListScopes;

	private bool fSiteSettingsUpgraded;

	private static string DeleteText = "delete";

	private void Page_Load(object sender, EventArgs e)
	{
		try
		{
			string text = SPHttpUtility.HtmlEncode(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ViewScopes_Toolbar_DisplayGroups_Text));
			pageTitle.Text = text;
			pageHeader.Text = text;
			AddBreadcrumbs(breadcrumbs, ScopesPageType.ListDisplayGroups, 0);
			SPWeb rootWeb = SPContext.Current.Site.RootWeb;
			if (rootWeb != null && rootWeb.AllProperties.Contains("SRCH_ENH_FTR_SCOPE") && (int)rootWeb.AllProperties["SRCH_ENH_FTR_SCOPE"] == 0)
			{
				pageLevelError.EncodedErrorText = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.Scopes_Error_EnhancedSrch_Disabled);
				return;
			}
			SiteSettings siteSettings = new SiteSettings(SPContext.Current.Site);
			if (siteSettings.GetUpgradeStatus() == SiteSettingsUpgradeStatus.UpgradeComplete)
			{
				fSiteSettingsUpgraded = true;
			}
			viewScopes.NavigateUrl = "viewscopes.aspx";
			viewScopes.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ViewScopes_PageTitle_Text);
			refreshButton.NavigateUrl = SPUtility.OriginalServerRelativeRequestUrl;
			refreshButton.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ViewScopes_Toolbar_Refresh_Text);
			refreshButton.ToolTip = refreshButton.Text;
			newDisplayGroupButton.NavigateUrl = "scopedisplaygroup.aspx";
			newDisplayGroupButton.Text = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.ViewScopes_Toolbar_NewDisplayGroup_Text);
			if (fSiteSettingsUpgraded)
			{
				newDisplayGroupButton.Visible = false;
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
		gridViewListScopes.AllowGrouping = false;
		gridViewListScopes.EnableViewState = false;
		gridViewListScopes.PagerSettings.Mode = PagerButtons.Numeric;
		gridViewListScopes.PagerSettings.PageButtonCount = 10;
		gridViewListScopes.PageIndexChanging += PageIndexChanging;
		if (!isPostBack)
		{
			Microsoft.Office.Server.Search.Administration.ScopesUtilities.EnsureConsumer(base.ScopesManager);
			DataTable listDisplayGroups = Microsoft.Office.Server.Search.Administration.ScopesUtilities.GetListDisplayGroups(base.ScopesManager);
			gridViewListScopes.DataSource = listDisplayGroups;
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
		int num = eventArgument.IndexOf(";");
		if (-1 == num)
		{
			return;
		}
		string a = eventArgument.Substring(0, num);
		int num2 = int.Parse(eventArgument.Substring(num + 1), CultureInfo.InvariantCulture);
		Uri siteUrl = new Uri(SPContext.Current.Site.Url);
		if (string.Equals(a, DeleteText, StringComparison.OrdinalIgnoreCase))
		{
			foreach (ScopeDisplayGroup item in base.ScopesManager.GetDisplayGroupsForSite(siteUrl))
			{
				if (item.ID == num2)
				{
					item.Delete();
					break;
				}
			}
		}
		SPUtility.Redirect(SPUtility.OriginalServerRelativeRequestUrl, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
	}
}
