using System;
using System.ComponentModel;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using System.Web.UI.WebControls.WebParts;
using System.Xml;
using System.Xml.Serialization;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Discovery.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:DLPHelpLinkWrapperWebPart")]
public sealed class DLPHelpLinkWrapperWebPart : Microsoft.SharePoint.WebPartPages.WebPart
{
	[DefaultValue("")]
	[WebPartStorage(Storage.Shared)]
	public string HelpLinkResource { get; set; }

	[DefaultValue("")]
	[WebPartStorage(Storage.Shared)]
	public string HelpLinkKey { get; set; }

	protected override void OnLoad(EventArgs e)
	{
		EnsureChildControls();
		base.OnLoad(e);
	}

	protected override void CreateChildControls()
	{
		string localizedString = SPUtility.GetLocalizedString(HelpLinkResource, null, (uint)CultureInfo.CurrentUICulture.LCID);
		string text = string.Format(localizedString, "<a href='javascript:HelpWindowKey(\"" + HelpLinkKey + "\")'>", "</a>");
		text = "<p>" + text + "</p>";
		ContentEditorWebPart contentEditorWebPart = new ContentEditorWebPart();
		contentEditorWebPart.ChromeType = PartChromeType.None;
		contentEditorWebPart.ChromeState = PartChromeState.Normal;
		XmlDocument xmlDocument = new XmlDocument();
		XmlElement xmlElement = xmlDocument.CreateElement("Content");
		xmlElement.InnerText = SPHttpUtility.HtmlDecode(text);
		contentEditorWebPart.Content = xmlElement;
		Controls.Add(contentEditorWebPart);
	}
}
