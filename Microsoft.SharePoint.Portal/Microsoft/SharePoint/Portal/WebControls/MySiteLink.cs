using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.Office.Server;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class MySiteLink : SPControl
{
	protected override void Render(HtmlTextWriter writer)
	{
		base.Render(writer);
		SPServiceContext current = SPServiceContext.Current;
		if (UserProfileApplicationProxy.IsAvailable(current))
		{
			UserProfileApplicationProxy proxy = UserProfileApplicationProxy.GetProxy(current);
			string mySitePortalUrl = proxy.GetMySitePortalUrl(ServerApplication.CurrentUrlZone, current);
			if (!string.IsNullOrEmpty(mySitePortalUrl))
			{
				string valueToEncode = StringResourceManager.GetString(LocStringId.MultPages_MySite_Label);
				writer.Write("<a href=\"" + SPHttpUtility.HtmlUrlAttributeEncode(HttpEncodingUtility.UrlPathEncode(mySitePortalUrl)) + "\" >" + SPHttpUtility.HtmlEncode(valueToEncode) + "</a>");
			}
		}
	}
}
