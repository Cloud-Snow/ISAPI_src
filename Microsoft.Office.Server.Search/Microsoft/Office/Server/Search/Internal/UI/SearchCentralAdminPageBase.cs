using System;
using System.Collections.Generic;
using System.IO;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Internal.UI;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SearchCentralAdminPageBase : GlobalAdminPageBase
{
	public static bool IsSearchSKU => SearchHelper.IsSearchSKU;

	public static string CentralAdministrationUrl => Microsoft.Office.Server.Search.Administration.SearchAdminUtils.GetCentralAdministrationUrl();

	protected override bool AccessibleByDelegatedAdminGroup => true;

	public SearchCentralAdminPageBase()
	{
		base.Init += SearchAdminCanaryValidate;
		base.Error += ErrorHandler;
	}

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		SearchAdminCanaryValidate(null, e);
	}

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		CssRegistration.Register("searchadmin.css");
	}

	protected override void OnError(EventArgs e)
	{
		ErrorHandler(null, e);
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
		if (ex is Microsoft.Office.Server.Search.Administration.DeletedConcurrencyException || ex is KeyNotFoundException || ex is FileNotFoundException || (ex2 != null && ex2.ErrorCode == -2147023838))
		{
			throw new SPException(Microsoft.SharePoint.Portal.WebControls.StringResourceManager.GetString(LocStringId.SearchSSPSettings_SearchUnavailable_Error));
		}
		if (ex is InvalidOperationException)
		{
			throw new SPException(ex.ToString());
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

	internal static void SearchAdminCanaryValidate(bool fHasWriteOperations, bool fRedirectForInvalidCanary)
	{
		if (fHasWriteOperations && !SPUtility.ValidateFormDigest())
		{
			SPUtility.HandleAccessDenied(new UnauthorizedAccessException());
		}
	}
}
