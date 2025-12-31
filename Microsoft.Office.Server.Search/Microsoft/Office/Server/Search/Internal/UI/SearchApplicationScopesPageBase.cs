using System.Security.Permissions;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SearchApplicationScopesPageBase : SearchApplicationAdminPageBase
{
	protected enum SSAScopesPageType
	{
		ViewScopes,
		AddScope,
		EditScope,
		ViewScopeSettings,
		AddRule,
		EditRule,
		UpdateSchedule
	}

	private ScopesManager scopesManager;

	protected ScopesManager ScopesManager
	{
		get
		{
			if (scopesManager == null)
			{
				InitScopesManager();
			}
			return scopesManager;
		}
	}

	internal void InitScopesManager()
	{
		scopesManager = new Scopes(base.CurrentSearchApplication);
	}

	protected void AddBreadcrumbs(BreadcrumbSection breadcrumbs, SSAScopesPageType page, int scope)
	{
		if (breadcrumbs == null || breadcrumbs.Controls == null)
		{
			return;
		}
		Breadcrumb breadcrumb = new Breadcrumb();
		breadcrumb.Label = SPHttpUtility.HtmlEncode(SPContext.Current.Web.Title);
		breadcrumb.NavigateUrl = SPContext.Current.Web.Url;
		breadcrumbs.Controls.Add(breadcrumb);
		breadcrumb.Label = SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SearchSettings_SearchAdminDashboardBreadcrumb));
		breadcrumb.NavigateUrl = FormatPageUrlWithSSAId(SPContext.Current.Site.RootWeb.Url + "/searchadministration.aspx");
		breadcrumbs.Controls.Add(breadcrumb);
		breadcrumb = new Breadcrumb();
		if (page == SSAScopesPageType.UpdateSchedule)
		{
			breadcrumb.Label = SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.UpdateSchedule_SearchAdminBreadcrumb));
		}
		else
		{
			breadcrumb.Label = SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.Scopes_SearchAdminBreadcrumb));
			if (page != SSAScopesPageType.ViewScopes)
			{
				breadcrumb.NavigateUrl = FormatPageUrlWithSSAId("viewscopes.aspx");
				breadcrumbs.Controls.Add(breadcrumb);
				breadcrumb = new Breadcrumb();
				if (page == SSAScopesPageType.AddScope)
				{
					breadcrumb.Label = SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddScope_SearchAdminBreadcrumb));
				}
				else
				{
					breadcrumb.Label = SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ScopeProperties_SearchAdminBreadcrumb));
					if (page != SSAScopesPageType.ViewScopeSettings)
					{
						breadcrumb.NavigateUrl = FormatPageUrlWithSSAId("viewscopesettings.aspx") + "&scope=" + scope;
						breadcrumbs.Controls.Add(breadcrumb);
						breadcrumb = new Breadcrumb();
						switch (page)
						{
						case SSAScopesPageType.EditScope:
							breadcrumb.Label = SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditScope_SearchAdminBreadcrumb));
							break;
						case SSAScopesPageType.AddRule:
							breadcrumb.Label = SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddScopeRule_SearchAdminBreadcrumb));
							break;
						default:
							breadcrumb.Label = SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditScopeRule_SearchAdminBreadcrumb));
							break;
						}
					}
				}
			}
		}
		breadcrumbs.Controls.Add(breadcrumb);
	}
}
