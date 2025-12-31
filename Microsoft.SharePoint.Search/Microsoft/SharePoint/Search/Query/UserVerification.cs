using System;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Search.Query;

internal static class UserVerification
{
	internal static void ThrowIfNotSiteAdmin(SPSite site)
	{
		if (!IsSiteAdmin(site))
		{
			ULS.SendTraceTag(1684891445u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "{0}", "The user does not have permission to perform this operation.");
			throw new UnauthorizedAccessException();
		}
	}

	internal static void ThrowIfNotSiteAuditor(SPSite site)
	{
		if (!IsSiteAuditor(site))
		{
			ULS.SendTraceTag(1684891446u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "{0}", "The user does not have permission to perform this operation.");
			throw new UnauthorizedAccessException();
		}
	}

	internal static bool IsSiteAdmin(SPSite site)
	{
		if (site == null)
		{
			return false;
		}
		try
		{
			return site.RootWeb.CurrentUser.IsSiteAdmin;
		}
		catch (Exception)
		{
			return false;
		}
	}

	internal static bool IsWebAuditor(SPWeb web)
	{
		bool result = false;
		if (web != null && web.CurrentUser != null)
		{
			try
			{
				result = web.CurrentUser.IsSiteAuditor;
			}
			catch (UnauthorizedAccessException)
			{
			}
		}
		return result;
	}

	internal static bool IsSiteAuditor(SPSite site)
	{
		if (site == null)
		{
			return false;
		}
		try
		{
			return site.RootWeb.CurrentUser.IsSiteAuditor;
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1684891449u, ULSCat.msoulscat_SEARCH_Admin, ex);
			return false;
		}
	}
}
