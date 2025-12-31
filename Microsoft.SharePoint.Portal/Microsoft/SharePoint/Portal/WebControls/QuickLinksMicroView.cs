using System;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Xml.Serialization;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:sharepoint:portal:quicklinks")]
public class QuickLinksMicroView : PrivacyItemViewer
{
	public QuickLinksMicroView()
		: base(new QuickLinkProvider())
	{
		_ResultListID = "SPS_QLMIC";
	}

	protected override void OnInit(object sender, EventArgs e)
	{
		_TextForNoResults = StringResourceManager.GetString(LocStringId.UserProfileViewer_QuickLinks_MyNoResults_Text);
		base.OnInit(sender, e);
	}

	protected override void RenderItemImage(PrivacyItem item, HtmlTextWriter writer)
	{
		string strIconDescription = StringResourceManager.GetString(LocStringId.UserProfileViewer_QuickLinks_Title_Text);
		string value = PrivacyItemViewer.SafeGetResourceFilePath(ResourceFileContext.SharedImage, "html16.gif");
		if (item is QuickLink quickLink)
		{
			value = SearchCommon.GetItemIconUrl(Page.Cache, null, quickLink.ContentClass, quickLink.Url, 16, out strIconDescription);
		}
		writer.AddAttribute(HtmlTextWriterAttribute.Src, value);
		writer.AddAttribute(HtmlTextWriterAttribute.Border, "0");
		writer.AddAttribute(HtmlTextWriterAttribute.Alt, strIconDescription);
		writer.RenderBeginTag(HtmlTextWriterTag.Img);
		writer.RenderEndTag();
	}

	protected override void RenderItemLink(PrivacyItem item, HtmlTextWriter writer)
	{
		if (item is SamplePrivacyItem)
		{
			writer.WriteEncodedText(item.Title);
			return;
		}
		QuickLink quickLink = (QuickLink)item;
		writer.AddAttribute(HtmlTextWriterAttribute.Href, quickLink.Url);
		writer.AddAttribute(HtmlTextWriterAttribute.Class, "ms-vb");
		writer.RenderBeginTag(HtmlTextWriterTag.A);
		writer.WriteEncodedText(item.Title);
		writer.RenderEndTag();
	}
}
