using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Publishing.Navigation;

namespace Microsoft.Office.Server.Search.WebControls;

public class RefinementToolPartUtilities
{
	internal static bool IsManagedNavigationEnabledOnSPWeb()
	{
		if (IsGlobalNavigationManagedNavigation(SPContext.Current.Web))
		{
			return true;
		}
		return IsCurrentNavigationManagedNavigation(SPContext.Current.Web);
	}

	internal static Guid GetTermStoreId()
	{
		WebNavigationSettings webNavigationSettings = new WebNavigationSettings(SPContext.Current.Web);
		return webNavigationSettings.GlobalNavigation.TermStoreId;
	}

	internal static Guid GetTermSetId()
	{
		WebNavigationSettings webNavigationSettings = new WebNavigationSettings(SPContext.Current.Web);
		return webNavigationSettings.GlobalNavigation.TermSetId;
	}

	private static bool IsCurrentNavigationManagedNavigation(SPWeb web)
	{
		WebNavigationSettings webNavigationSettings = new WebNavigationSettings(web);
		if (webNavigationSettings.LoadError != null)
		{
			ULS.SendTraceTag(2135065u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "TaxonomyRefinementScritWebPart - Failed to load navigaiontion setting for web, assuming managed navigation is not used for current navigation. {0}", webNavigationSettings.LoadError);
			return false;
		}
		switch (webNavigationSettings.CurrentNavigation.Source)
		{
		case StandardNavigationSource.InheritFromParentWeb:
			if (web.ParentWeb == null)
			{
				return false;
			}
			return IsCurrentNavigationManagedNavigation(web.ParentWeb);
		case StandardNavigationSource.TaxonomyProvider:
			return true;
		default:
			return false;
		}
	}

	private static bool IsGlobalNavigationManagedNavigation(SPWeb web)
	{
		WebNavigationSettings webNavigationSettings = new WebNavigationSettings(web);
		if (webNavigationSettings.LoadError != null)
		{
			ULS.SendTraceTag(2135066u, ULSCat.msoulscat_SEARCH_Query, ULSTraceLevel.Verbose, "TaxonomyRefinementScritWebPart - Failed to load navigaiontion setting for web, assuming managed navigation is not used for global navigation. {0}", webNavigationSettings.LoadError);
			return false;
		}
		switch (webNavigationSettings.GlobalNavigation.Source)
		{
		case StandardNavigationSource.InheritFromParentWeb:
			if (web.ParentWeb == null)
			{
				return false;
			}
			return IsGlobalNavigationManagedNavigation(web.ParentWeb);
		case StandardNavigationSource.TaxonomyProvider:
			return true;
		default:
			return false;
		}
	}
}
