using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Threading;
using System.Web;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Search.Utilities;
using Microsoft.Office.Server.Search.WebControls;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SearchObjectAdminPageBase : LayoutsPageBase
{
	protected SearchObjectLevel? _PageLevel;

	protected SearchObjectOwner _PageOwner;

	protected ISearchServiceApplication _SearchApplication;

	protected BreadcrumbSection breadcrumbs;

	internal static Dictionary<SearchObjectLevel, Microsoft.Office.Server.Search.LocStringId> LevelGroupLSIDs = new Dictionary<SearchObjectLevel, Microsoft.Office.Server.Search.LocStringId>
	{
		{
			SearchObjectLevel.SPWeb,
			Microsoft.Office.Server.Search.LocStringId.SearchObjectAdmin_SPWebGroup
		},
		{
			SearchObjectLevel.SPSite,
			Microsoft.Office.Server.Search.LocStringId.SearchObjectAdmin_SPSiteGroup
		},
		{
			SearchObjectLevel.SPSiteSubscription,
			Microsoft.Office.Server.Search.LocStringId.SearchObjectAdmin_SPSiteSubscriptionGroup
		},
		{
			SearchObjectLevel.Ssa,
			Microsoft.Office.Server.Search.LocStringId.SearchObjectAdmin_SSAGroup
		}
	};

	internal static Dictionary<SearchObjectLevel, Microsoft.Office.Server.Search.LocStringId> CurrentLevelGroupLSIDs = new Dictionary<SearchObjectLevel, Microsoft.Office.Server.Search.LocStringId>
	{
		{
			SearchObjectLevel.SPWeb,
			Microsoft.Office.Server.Search.LocStringId.SearchObjectAdmin_CurrentSPWebGroup
		},
		{
			SearchObjectLevel.SPSite,
			Microsoft.Office.Server.Search.LocStringId.SearchObjectAdmin_CurrentSPSiteGroup
		},
		{
			SearchObjectLevel.SPSiteSubscription,
			Microsoft.Office.Server.Search.LocStringId.SearchObjectAdmin_CurrentSPSiteSubscriptionGroup
		},
		{
			SearchObjectLevel.Ssa,
			Microsoft.Office.Server.Search.LocStringId.SearchObjectAdmin_CurrentSSAGroup
		}
	};

	internal static Dictionary<SearchObjectLevel, Microsoft.Office.Server.Search.LocStringId> CurrentLevelLSIDs = new Dictionary<SearchObjectLevel, Microsoft.Office.Server.Search.LocStringId>
	{
		{
			SearchObjectLevel.SPWeb,
			Microsoft.Office.Server.Search.LocStringId.SearchObjectAdmin_CurrentSPWeb
		},
		{
			SearchObjectLevel.SPSite,
			Microsoft.Office.Server.Search.LocStringId.SearchObjectAdmin_CurrentSPSite
		},
		{
			SearchObjectLevel.SPSiteSubscription,
			Microsoft.Office.Server.Search.LocStringId.SearchObjectAdmin_CurrentSPSiteSubscription
		},
		{
			SearchObjectLevel.Ssa,
			Microsoft.Office.Server.Search.LocStringId.SearchObjectAdmin_CurrentSSA
		}
	};

	internal static Dictionary<SearchObjectLevel, string> LevelParameterValues = new Dictionary<SearchObjectLevel, string>
	{
		{
			SearchObjectLevel.SPWeb,
			"site"
		},
		{
			SearchObjectLevel.SPSite,
			"sitecol"
		},
		{
			SearchObjectLevel.SPSiteSubscription,
			"tenant"
		},
		{
			SearchObjectLevel.Ssa,
			"service"
		}
	};

	protected string PageLevelParam => GetPageLevelParam(_PageLevel.Value);

	protected Guid SearchApplicationId => GetCurrentSearchApplicationId(Page.Request);

	protected bool IsSearchApplicationExtended
	{
		get
		{
			if (ViewState["ExtendedApplication"] == null)
			{
				SearchServiceApplication searchServiceApplication = _SearchApplication as SearchServiceApplication;
				if (searchServiceApplication == null)
				{
					return false;
				}
				ViewState["ExtendedApplication"] = false;
			}
			return (bool)ViewState["ExtendedApplication"];
		}
	}

	protected bool IsReadOnlyMode
	{
		get
		{
			if (ViewState["ReadOnlyMode"] == null)
			{
				return false;
			}
			return (bool)ViewState["ReadOnlyMode"];
		}
		set
		{
			ViewState["ReadOnlyMode"] = value;
		}
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		CssRegistration.Register("searchadmin.css");
	}

	public SearchObjectAdminPageBase()
	{
		base.Init += SearchAdminCanaryValidate;
		base.Init += DoAccessControl;
		base.Error += ErrorHandler;
	}

	internal void ErrorHandler(object sender, EventArgs e)
	{
		Exception lastError = base.Server.GetLastError();
		Exception ex = lastError;
		while (ex.InnerException != null)
		{
			ex = ex.InnerException;
		}
		ULS.SendExceptionTag(4018242u, ULSCat.msoulscat_SEARCH_Admin, ex);
		if (ex is SearchServiceNotFoundException)
		{
			ErrorUtility.RedirectToStandardErrorPage(string.Format(CultureInfo.InvariantCulture, ex.Message));
			return;
		}
		throw ex;
	}

	internal void SearchAdminCanaryValidate(object sender, EventArgs e)
	{
		if (Page.IsPostBack)
		{
			SearchAdminCanaryValidate(fHasWriteOperations: true, fRedirectForInvalidCanary: true);
		}
	}

	private void DoAccessControl(object sender, EventArgs e)
	{
		string text = HttpContext.Current.Request["level"];
		string.IsNullOrEmpty(text);
		SPWeb web = SPContext.Current.Web;
		if (!string.IsNullOrEmpty(text) && web != null && web.CurrentUser != null && Microsoft.Office.Server.Search.Utilities.SPSearchUtility.DoesUserHavePermissions(base.Web, SPBasePermissions.ViewFormPages))
		{
			SPSite site = web.Site;
			if (text.Equals(LevelParameterValues[SearchObjectLevel.SPWeb]))
			{
				if (Microsoft.Office.Server.Search.Query.UserVerification.IsWebAuditor(web) || Microsoft.Office.Server.Search.Utilities.SPSearchUtility.DoesUserHavePermissions(web, SPBasePermissions.CancelCheckout))
				{
					_PageLevel = SearchObjectLevel.SPWeb;
					_SearchApplication = GetSearchServiceApplicationProxy();
				}
			}
			else if (text.Equals(LevelParameterValues[SearchObjectLevel.SPSite]))
			{
				if (Microsoft.Office.Server.Search.Query.UserVerification.IsSiteAuditor(site))
				{
					_PageLevel = SearchObjectLevel.SPSite;
					_SearchApplication = GetSearchServiceApplicationProxy();
				}
			}
			else if (text.Equals(LevelParameterValues[SearchObjectLevel.SPSiteSubscription]))
			{
				if (site != null && site.AdministrationSiteType == SPAdministrationSiteType.TenantAdministration)
				{
					if (SPContext.Current.SiteSubscription == null || null == SPContext.Current.Site.SiteSubscription.Id)
					{
						throw new SPException(SPResource.GetString(CultureInfo.CurrentUICulture, "TenantAdminNoSiteSubscription"));
					}
					if (Microsoft.Office.Server.Search.WebControls.SearchCommon.IsUserAnonymous)
					{
						SPUtility.SendAccessDeniedHeader(new UnauthorizedAccessException(SPResource.GetString("TenantAdminAnonUsersAreNotAllowed")));
					}
					if (Microsoft.Office.Server.Search.Utilities.SPSearchUtility.DoesUserHavePermissions(web, SPBasePermissions.ViewPages))
					{
						_PageLevel = SearchObjectLevel.SPSiteSubscription;
						_SearchApplication = GetSearchServiceApplicationProxy();
					}
				}
			}
			else if (text.Equals(LevelParameterValues[SearchObjectLevel.Ssa]))
			{
				string text2 = Context.Request.RawUrl.ToLowerInvariant();
				if (!text2.StartsWith("/_admin/"))
				{
					SPUtility.HandleAccessDenied(new UnauthorizedAccessException(SPResource.GetString("AdminVs401Message")));
				}
				WindowsSecurity.EnsureNTAuthentication(Context);
				SPFarm local = SPFarm.Local;
				if (null == local)
				{
					throw new InvalidOperationException(SPResource.GetString("NoFarmObject"));
				}
				if (site != null && IsCentralAdministrationSite(site))
				{
					Microsoft.Office.Server.Search.Query.UserVerification.ThrowIfNotSearchAdmin(GetSearchServiceApplication());
					_SearchApplication = GetSearchServiceApplication();
					_PageLevel = SearchObjectLevel.Ssa;
				}
			}
			if (_PageLevel.HasValue)
			{
				_PageOwner = new SearchObjectOwner(_PageLevel.Value, web);
				HttpContext.Current.Cache.Insert("SearchAdminPageLevel", _PageLevel.Value);
			}
		}
		if (_PageOwner == null)
		{
			SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
		}
	}

	internal static void SearchAdminCanaryValidate(bool fHasWriteOperations, bool fRedirectForInvalidCanary)
	{
		if (fHasWriteOperations && !SPUtility.ValidateFormDigest())
		{
			SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
		}
	}

	protected virtual bool IsSiteSettingsUpgradeRequired()
	{
		return false;
	}

	protected void UpgradeSiteSettingsWithRedirect(string redirectLink, SPRedirectFlags redirectOptions)
	{
		if (!Page.IsPostBack)
		{
			ULS.SendTraceTag(2484361u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, string.Format(CultureInfo.InvariantCulture, "Site upgrade is not supported for GET Request. Redirect url '{0}'.", new object[1] { redirectLink }));
			return;
		}
		if (IsSiteSettingsUpgradeRequired())
		{
			if (_PageLevel != SearchObjectLevel.SPSite)
			{
				SearchObjectLevel? pageLevel = _PageLevel;
				if (pageLevel.GetValueOrDefault() != SearchObjectLevel.SPWeb || !pageLevel.HasValue)
				{
					goto IL_01a0;
				}
			}
			SPSite site = SPContext.Current.Site;
			SiteSettings siteSettings = new SiteSettings(site);
			if (siteSettings.GetUpgradeStatus() != SiteSettingsUpgradeStatus.UpgradeComplete)
			{
				try
				{
					using SPLongOperation sPLongOperation = new SPLongOperation(this);
					sPLongOperation.LeadingHTML = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdmin_SiteSettingsUpgrade_Label);
					sPLongOperation.Begin();
					try
					{
						SiteSettingsUpgradeStatus siteSettingsUpgradeStatus = siteSettings.Upgrade();
						if (siteSettingsUpgradeStatus == SiteSettingsUpgradeStatus.NotUpgraded)
						{
							ErrorUtility.RedirectToStandardErrorPage(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdmin_SiteSettingsUpgradeNotStarted_Label));
						}
						if (siteSettingsUpgradeStatus == SiteSettingsUpgradeStatus.UpgradeInProgress)
						{
							ErrorUtility.RedirectToStandardErrorPage(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdmin_SiteSettingsUpgrade_Label));
						}
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(2209226u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Exception while upgrading site settings: {0}", new object[1] { ex.ToString() }));
						ErrorUtility.RedirectToStandardErrorPage(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdmin_SiteSettingsUpgradeError_Label));
					}
					sPLongOperation.End(redirectLink, redirectOptions, Context, null);
				}
				catch (ThreadAbortException)
				{
				}
				catch (Exception ex3)
				{
					ULS.SendTraceTag(2209227u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, string.Format(CultureInfo.InvariantCulture, "Exception while upgrading site settings: {0}", new object[1] { ex3.ToString() }));
					ErrorUtility.RedirectToStandardErrorPage(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchAdmin_SiteSettingsUpgradeError_Label));
					return;
				}
			}
		}
		goto IL_01a0;
		IL_01a0:
		SPUtility.Redirect(redirectLink, redirectOptions, HttpContext.Current);
	}

	protected static bool IsCentralAdministrationSite(SPSite site)
	{
		if (site == null)
		{
			throw new ArgumentNullException("site");
		}
		if (site.WebApplication is SPAdministrationWebApplication)
		{
			return true;
		}
		return false;
	}

	protected static void GetSearchObjectLevel(string level, out SearchObjectLevel objectLevel)
	{
		if (level.Equals(LevelParameterValues[SearchObjectLevel.SPWeb]))
		{
			objectLevel = SearchObjectLevel.SPWeb;
			return;
		}
		if (level.Equals(LevelParameterValues[SearchObjectLevel.SPSite]))
		{
			objectLevel = SearchObjectLevel.SPSite;
			return;
		}
		if (level.Equals(LevelParameterValues[SearchObjectLevel.SPSiteSubscription]))
		{
			objectLevel = SearchObjectLevel.SPSiteSubscription;
			return;
		}
		if (level.Equals(LevelParameterValues[SearchObjectLevel.Ssa]))
		{
			objectLevel = SearchObjectLevel.Ssa;
			return;
		}
		objectLevel = SearchObjectLevel.SPWeb;
		ErrorUtility.RedirectToStandardErrorPage(string.Format(CultureInfo.InvariantCulture, Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.IncorrectSearchObjectLevel), new object[1] { string.Empty }));
	}

	internal static string GetPageLevelParam(SearchObjectLevel level)
	{
		return "level=" + LevelParameterValues[level];
	}

	private SearchServiceApplicationProxy GetSearchServiceApplicationProxy()
	{
		SearchServiceApplicationProxy searchServiceApplicationProxy = SPServiceContext.Current.GetDefaultProxy(typeof(SearchServiceApplicationProxy)) as SearchServiceApplicationProxy;
		if (searchServiceApplicationProxy == null)
		{
			throw new SearchServiceNotFoundException();
		}
		return searchServiceApplicationProxy;
	}

	private Guid GetCurrentSearchApplicationId(HttpRequest request)
	{
		Guid result = Guid.Empty;
		if (!string.IsNullOrEmpty(request.QueryString["appid"]))
		{
			try
			{
				result = new Guid(request.QueryString["appid"]);
			}
			catch (FormatException)
			{
				result = Guid.Empty;
			}
		}
		return result;
	}

	private SearchServiceApplication GetSearchServiceApplication()
	{
		Guid currentSearchApplicationId = GetCurrentSearchApplicationId(HttpContext.Current.Request);
		if (currentSearchApplicationId == Guid.Empty)
		{
			return null;
		}
		SearchServiceApplication searchServiceApplication = SearchService.Service.SearchApplications.GetValue<SearchServiceApplication>(currentSearchApplicationId);
		if (searchServiceApplication != null)
		{
			searchServiceApplication = searchServiceApplication.Clone() as SearchServiceApplication;
		}
		return searchServiceApplication;
	}

	protected Breadcrumb GetSiteSettingsPageBreadcrumb()
	{
		Breadcrumb breadcrumb = new Breadcrumb();
		breadcrumb.NavigateUrl = "settings.aspx";
		breadcrumb.Label = SPHttpUtility.HtmlEncode(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SiteSettings_SearchAdminBreadcrumb));
		return breadcrumb;
	}
}
