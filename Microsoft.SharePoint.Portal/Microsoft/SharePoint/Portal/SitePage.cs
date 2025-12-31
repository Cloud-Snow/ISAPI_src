using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Portal.WebControls;

namespace Microsoft.SharePoint.Portal;

/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</summary>
[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
public class SitePage : PageBase
{
	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</summary>
	public SitePage()
	{
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</summary>
	/// <param name="e"></param>
	protected override void OnInit(EventArgs e)
	{
		SiteInfo.RedirectToErrorPageIfProductHasExpired();
		base.OnInit(e);
	}

	/// <summary>This class or member is deprecated. When you upgrade or write new applications that use this class or member, use the new class or member instead.</summary>
	/// <param name="e"></param>
	protected override void OnPreRender(EventArgs e)
	{
		SPWeb sPWeb = SiteInfo.CurrentWeb();
		if (sPWeb == null)
		{
			CURLBuilder.RedirectToError(LocStringId.Error_NoPermission);
			return;
		}
		if (!sPWeb.DoesUserHavePermissions(SPBasePermissions.ViewPages))
		{
			CURLBuilder.RedirectToError(LocStringId.Error_NoPermission);
		}
		base.OnPreRender(e);
	}
}
