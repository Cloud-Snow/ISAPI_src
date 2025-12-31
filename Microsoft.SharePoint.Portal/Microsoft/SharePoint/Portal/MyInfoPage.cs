using System;

namespace Microsoft.SharePoint.Portal;

public class MyInfoPage : SiteAdminPage
{
	protected override void OnLoad(EventArgs args)
	{
		base.OnLoad(args);
		SPContext.Current.Web.CheckPermissions(SPBasePermissions.ViewFormPages);
	}
}
