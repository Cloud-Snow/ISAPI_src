using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class AboutUsWebPart : WebPart
{
	protected override void RenderWebPart(HtmlTextWriter output)
	{
		base.RenderWebPart(output);
		SPWeb web = SPContext.Current.Web;
		if (!CommunityUtils.IsCommunitySiteFeatureActivated(web))
		{
			output.RenderBeginTag(HtmlTextWriterTag.Div);
			output.WriteEncodedText(StringResourceManager.GetString(LocStringId.Communities_Webpart_Message));
			output.RenderEndTag();
			return;
		}
		DateTime date = ((!web.AllProperties.ContainsKey(CommunitiesConstants.CommunityEstablishedDateKey)) ? web.Created : ((DateTime)web.AllProperties[CommunitiesConstants.CommunityEstablishedDateKey]));
		output.AddAttribute("class", "ms-metadata ms-comm-aboutUsEstablishedLabel");
		output.RenderBeginTag(HtmlTextWriterTag.Div);
		output.WriteEncodedText(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.Communities_AboutUs_Established), new object[1] { SPUtility.FormatDate(web, date, SPDateFormat.DateOnly) }));
		output.RenderEndTag();
	}

	protected override bool RequiresWebPartClientScript()
	{
		return false;
	}
}
