using System.Security.Permissions;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class ScopesPageBase : SearchAdminPageBase
{
	protected enum ScopesPageType
	{
		ViewScopes,
		AddScope,
		EditScope,
		ViewScopeSettings,
		AddRule,
		EditRule,
		AddScopeDisplayGroup,
		EditScopeDisplayGroup,
		ListDisplayGroups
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
		SearchObjectOwner owner = new SearchObjectOwner(SearchObjectLevel.SPSite, SPContext.Current.Site.RootWeb);
		scopesManager = new RemoteScopes(SPServiceContext.Current, owner);
	}

	protected void AddBreadcrumbs(BreadcrumbSection breadcrumbs, ScopesPageType page, int scope)
	{
		if (breadcrumbs == null || breadcrumbs.Controls == null)
		{
			return;
		}
		Breadcrumb breadcrumb = new Breadcrumb();
		breadcrumb.Label = SPHttpUtility.HtmlEncode(SPContext.Current.Web.Title);
		breadcrumb.NavigateUrl = SPContext.Current.Web.Url;
		breadcrumbs.Controls.Add(breadcrumb);
		breadcrumb = new Breadcrumb();
		breadcrumb.Label = SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SiteSettings_SearchAdminBreadcrumb));
		breadcrumb.NavigateUrl = "settings.aspx";
		breadcrumbs.Controls.Add(breadcrumb);
		breadcrumb = new Breadcrumb();
		breadcrumb.Label = SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.Scopes_SearchAdminBreadcrumb));
		if (page != ScopesPageType.ViewScopes)
		{
			breadcrumb.NavigateUrl = "viewscopes.aspx";
			breadcrumbs.Controls.Add(breadcrumb);
			breadcrumb = new Breadcrumb();
			switch (page)
			{
			case ScopesPageType.AddScope:
				breadcrumb.Label = SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddScope_SearchAdminBreadcrumb));
				break;
			case ScopesPageType.AddScopeDisplayGroup:
				breadcrumb.Label = SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddScopeDisplayGroup_SearchAdminBreadcrumb));
				break;
			case ScopesPageType.EditScopeDisplayGroup:
				breadcrumb.Label = SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditScopeDisplayGroup_SearchAdminBreadcrumb));
				break;
			default:
				breadcrumb.Label = SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.ScopeProperties_SearchAdminBreadcrumb));
				if (page != ScopesPageType.ViewScopeSettings)
				{
					breadcrumb.NavigateUrl = "viewscopesettings.aspx?scope=" + scope;
					breadcrumbs.Controls.Add(breadcrumb);
					breadcrumb = new Breadcrumb();
					switch (page)
					{
					case ScopesPageType.EditScope:
						breadcrumb.Label = SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditScope_SearchAdminBreadcrumb));
						break;
					case ScopesPageType.AddRule:
						breadcrumb.Label = SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.AddScopeRule_SearchAdminBreadcrumb));
						break;
					default:
						breadcrumb.Label = SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.EditScopeRule_SearchAdminBreadcrumb));
						break;
					}
				}
				break;
			}
		}
		breadcrumbs.Controls.Add(breadcrumb);
	}
}
