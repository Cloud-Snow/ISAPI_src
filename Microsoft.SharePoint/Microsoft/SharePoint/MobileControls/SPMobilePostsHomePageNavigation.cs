using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders a link to the home page of a mobile blog site. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("Use SPMobileHomePageNavigation class instead.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobilePostsHomePageNavigation : SPMobileHomePageNavigation
{
	protected override string PageFileName
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return "bloghome.aspx";
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override string GenerateUrl()
	{
		string pageUrl = SPMobileUtility.GetPageUrl(PageFileName, Web);
		if (!string.IsNullOrEmpty(pageUrl))
		{
			return pageUrl;
		}
		return base.GenerateUrl();
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobilePostsHomePageNavigation" /> class. </summary>
	public SPMobilePostsHomePageNavigation()
	{
	}
}
