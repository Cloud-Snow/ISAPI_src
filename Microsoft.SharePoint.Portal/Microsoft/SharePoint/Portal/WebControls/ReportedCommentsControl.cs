using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ReportedCommentsControl : Control
{
	private SPListItem discussionItem;

	public SPListItem DiscussionItem
	{
		get
		{
			return discussionItem;
		}
		set
		{
			discussionItem = value;
		}
	}

	protected override void Render(HtmlTextWriter output)
	{
		SPWeb contextWeb = SPControl.GetContextWeb(Context);
		if (discussionItem == null)
		{
			return;
		}
		SPFieldLookupValueCollection sPFieldLookupValueCollection = discussionItem[CommunitiesConstants.AbuseReportsReporterLookupFieldName] as SPFieldLookupValueCollection;
		SPFieldLookupValueCollection sPFieldLookupValueCollection2 = discussionItem[CommunitiesConstants.AbuseReportsCommentsLookupFieldName] as SPFieldLookupValueCollection;
		output.AddAttribute("class", "ms-noList");
		output.RenderBeginTag("ul");
		int count = sPFieldLookupValueCollection2.Count;
		for (int i = 0; i < count; i = checked(i + 1))
		{
			SPFieldLookupValue sPFieldLookupValue = sPFieldLookupValueCollection[i];
			SPFieldLookupValue sPFieldLookupValue2 = sPFieldLookupValueCollection2[i];
			if (sPFieldLookupValue != null && sPFieldLookupValue2 != null && int.TryParse(sPFieldLookupValue.LookupValue, out var result))
			{
				output.AddAttribute("class", "ms-comm-ReportCommentItem");
				output.AddAttribute("id", ClientID + "_ReporterItem" + i);
				output.RenderBeginTag("li");
				SPUser byID = contextWeb.SiteUsers.GetByID(result);
				output.AddAttribute("class", "ms-comm-Reporter");
				output.RenderBeginTag("div");
				output.Write(SPHttpUtility.HtmlEncode(byID.Name + ":"));
				output.RenderEndTag();
				output.AddAttribute("class", "ms-comm-ReportedComments ms-metadata");
				output.RenderBeginTag("div");
				output.Write(SPHttpUtility.HtmlEncode(sPFieldLookupValue2.LookupValue));
				output.RenderEndTag();
				output.RenderEndTag();
			}
		}
		output.RenderEndTag();
	}
}
