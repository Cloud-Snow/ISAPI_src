using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Portal.WebControls;

namespace Microsoft.SharePoint.Portal;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SiteAdminPageNoBrowserCheck : PageBase
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public SiteAdminPageNoBrowserCheck()
	{
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		if (HttpContext.Current != null && HttpContext.Current.Request != null && !HttpContext.Current.Request.CurrentExecutionFilePath.EndsWith("/error.aspx", StringComparison.OrdinalIgnoreCase))
		{
			SiteInfo.RedirectToErrorPageIfProductHasExpired();
		}
		base.OnInit(e);
	}
}
