using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.WebControls.UserProfileHelper;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class PublicSpaceRedirect : SPControl, IDesignTimeHtmlProvider
{
	public PublicSpaceRedirect()
	{
		base.Load += LoadControl;
	}

	string IDesignTimeHtmlProvider.GetDesignTimeHtml()
	{
		return StringResourceManager.GetString(LocStringId.UserProfile_PublicRedirect_Text);
	}

	private void LoadControl(object sender, EventArgs e)
	{
		SPSite site = SPContext.Current.Site;
		string text = string.Empty;
		SPServiceContext current = SPServiceContext.Current;
		UserProfileApplicationProxy proxy = UserProfileApplicationProxy.GetProxy(current);
		string mySitePortalUrl = proxy.GetMySitePortalUrl(site.Zone, current);
		if (mySitePortalUrl != null)
		{
			text = PersonalSpaceGlobal.EnsureTrailingSlash(mySitePortalUrl) + "Person.aspx";
		}
		string query = SPAlternateUrl.ContextUri.Query;
		SPUtility.Redirect(text + query, SPRedirectFlags.DoNotEncodeUrl, HttpContext.Current);
	}

	protected override void Render(HtmlTextWriter output)
	{
	}
}
