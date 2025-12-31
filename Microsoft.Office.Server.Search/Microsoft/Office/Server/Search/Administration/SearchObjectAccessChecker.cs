using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Query;
using Microsoft.Office.Server.Search.Utilities;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Search.Administration;

internal sealed class SearchObjectAccessChecker : Microsoft.Office.Server.Search.Administration.ISearchObjectAccessChecker
{
	public bool CheckChildFarmRights(SearchObjectOwner owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight right, bool throwException)
	{
		if (owner.Level == SearchObjectLevel.Ssa)
		{
			return true;
		}
		if (!ValidateFormDigest(right, throwException))
		{
			return false;
		}
		if (!HasRightsToLevel(owner, right))
		{
			if (throwException)
			{
				throw new UnauthorizedAccessException();
			}
			return false;
		}
		return true;
	}

	public static bool CheckParentFarmRights(IInternalSearchServiceApplication app, SearchObjectLevel level, Microsoft.Office.Server.Search.Administration.SearchObjectRight right, bool throwException)
	{
		if (level == SearchObjectLevel.Ssa && right == Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage && !Microsoft.Office.Server.Search.Query.UserVerification.IsSearchAdmin(app))
		{
			if (throwException)
			{
				throw new UnauthorizedAccessException();
			}
			return false;
		}
		return true;
	}

	private bool HasRightsToLevel(SearchObjectOwner owner, Microsoft.Office.Server.Search.Administration.SearchObjectRight right)
	{
		if (owner.Context == null)
		{
			ULS.SendTraceTag(632709u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Unexpected, "SearchObjectAccessChecker.HasRightsToLevel - Tried to verify if the current user has access to owner {0}, but it was not cached. This is unexpected!", owner.ToString());
			return false;
		}
		bool result = false;
		switch (owner.Level)
		{
		case SearchObjectLevel.SPWeb:
			if (owner.SPWebId != Guid.Empty)
			{
				result = CurrentUserHasAccessToWeb(owner.Context, right);
			}
			break;
		case SearchObjectLevel.SPSite:
			if (owner.SPSiteId != Guid.Empty)
			{
				result = CurrentUserHasAccessToSite(owner.Context, right);
			}
			break;
		case SearchObjectLevel.SPSiteSubscription:
			if (owner.SPSiteSubscriptionId != Guid.Empty)
			{
				result = CurrentUserHasAccessToSiteSubscription(owner.Context, right);
			}
			break;
		}
		return result;
	}

	private bool CurrentUserHasAccessToWeb(SPContext context, Microsoft.Office.Server.Search.Administration.SearchObjectRight right)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.Web == null)
		{
			throw new InvalidOperationException("context.Web is Null");
		}
		if (context.Web.CurrentUser != null)
		{
			switch (right)
			{
			case Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage:
				return Microsoft.Office.Server.Search.Utilities.SPSearchUtility.DoesUserHavePermissions(context.Web, SPBasePermissions.CancelCheckout);
			case Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read:
				return Microsoft.Office.Server.Search.Utilities.SPSearchUtility.DoesUserHavePermissions(context.Web, SPBasePermissions.ViewPages);
			}
		}
		else
		{
			ULS.SendTraceTag(632710u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Medium, "SearchObjectAccessChecker.CurrentUserHasAccessToWeb - Could not verify if the current user has access to the web {0}, because there's no current user in the passed web", context.Web.Url);
		}
		return false;
	}

	private bool CurrentUserHasAccessToSite(SPContext context, Microsoft.Office.Server.Search.Administration.SearchObjectRight right)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.Web == null)
		{
			throw new InvalidOperationException("context.Web is Null");
		}
		switch (right)
		{
		case Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage:
			if (context.Web == null)
			{
				return false;
			}
			return context.Web.CurrentUser.IsSiteAdmin;
		case Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read:
			return CurrentUserHasAccessToWeb(context, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read);
		default:
			return false;
		}
	}

	private bool CurrentUserHasAccessToSiteSubscription(SPContext context, Microsoft.Office.Server.Search.Administration.SearchObjectRight right)
	{
		if (context == null)
		{
			throw new ArgumentNullException("context");
		}
		if (context.Site == null)
		{
			throw new InvalidOperationException("context.Site is Null");
		}
		switch (right)
		{
		case Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage:
			if (context.Site.AdministrationSiteType == SPAdministrationSiteType.TenantAdministration)
			{
				return CurrentUserHasAccessToWeb(context, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read);
			}
			return false;
		case Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read:
			return CurrentUserHasAccessToWeb(context, Microsoft.Office.Server.Search.Administration.SearchObjectRight.Read);
		default:
			return false;
		}
	}

	private static bool ValidateFormDigest(Microsoft.Office.Server.Search.Administration.SearchObjectRight right, bool throwException)
	{
		if (right == Microsoft.Office.Server.Search.Administration.SearchObjectRight.Manage && !SPUtility.ValidateFormDigest())
		{
			if (throwException)
			{
				throw new UnauthorizedAccessException();
			}
			return false;
		}
		return true;
	}
}
