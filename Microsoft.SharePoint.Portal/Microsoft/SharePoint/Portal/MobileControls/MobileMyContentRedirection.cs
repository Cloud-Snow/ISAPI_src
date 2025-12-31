using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Portal.MobileControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public class MobileMyContentRedirection : SPMobileComponent
{
	protected override void OnInit(EventArgs e)
	{
		string url = SPHttpUtility.UrlPathEncode(Web.Url, allowHashParameter: true, encodeUnicodeCharacters: true);
		url = SPMobileUtility.AppendMobileQueryString(url, redirectToMobilePage: true);
		SPUtility.Redirect(url, SPRedirectFlags.DoNotEncodeUrl, Context);
	}

	public MobileMyContentRedirection()
	{
	}
}
