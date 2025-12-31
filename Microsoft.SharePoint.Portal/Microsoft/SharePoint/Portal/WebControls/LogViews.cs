using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class LogViews : LogViewBase
{
	protected override void Render(HtmlTextWriter output)
	{
		string leftPart = SPAlternateUrl.ContextUri.GetLeftPart(UriPartial.Path);
		string text = leftPart.Substring(checked(leftPart.LastIndexOf("/") + 1));
		bool selected = text.Equals("logviewer.aspx", StringComparison.OrdinalIgnoreCase);
		bool selected2 = text.Equals("logsummary.aspx", StringComparison.OrdinalIgnoreCase);
		RenderHeader(output, LocStringId.LogViews_View_Label);
		RenderItem(output, selected2, "LogSummary.aspx", LocStringId.LogViews_LogSummary_Label);
		RenderItem(output, selected, "LogViewer.aspx", LocStringId.LogViews_LogDetails_Label);
		RenderFooter(output);
	}
}
