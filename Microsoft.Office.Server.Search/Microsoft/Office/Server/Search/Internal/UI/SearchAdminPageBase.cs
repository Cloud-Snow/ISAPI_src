using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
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
public class SearchAdminPageBase : LayoutsPageBase
{
	public static bool IsSearchSKU => SearchHelper.IsSearchSKU;

	public static string CentralAdministrationUrl => Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetCentralAdministrationUrl();

	protected static SearchServiceApplicationProxy CurrentSearchApplicationProxy => (SearchServiceApplicationProxy)SearchServiceApplicationProxy.GetProxy(SPServiceContext.Current);

	public SearchAdminPageBase()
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
		COMException ex2 = ex as COMException;
		if (ex is Microsoft.Office.Server.Search.Administration.DeletedConcurrencyException || ex is KeyNotFoundException || ex is FileNotFoundException || ex is InvalidOperationException || (ex2 != null && ex2.ErrorCode == -2147023838))
		{
			throw new SPException(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SearchSSPSettings_SearchUnavailable_Error));
		}
		if (ex is Microsoft.Office.Server.Search.Administration.UpdatedConcurrencyException)
		{
			throw new SPException(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SearchSSPSettings_SearchRefresh_Error));
		}
		throw lastError;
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
		SPSite site = SPContext.Current.Site;
		if (site != null && !IsCentralAdministrationSite(site) && !Microsoft.Office.Server.Search.Query.UserVerification.IsSiteAuditor(site) && !IsTenantAdminSite())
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

	protected static bool IsTenantAdminSite()
	{
		return SPContext.Current.Site.AdministrationSiteType == SPAdministrationSiteType.TenantAdministration;
	}
}
