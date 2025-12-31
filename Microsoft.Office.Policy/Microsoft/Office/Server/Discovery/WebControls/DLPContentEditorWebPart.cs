using System;
using System.ComponentModel;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI.WebControls.WebParts;
using System.Xml;
using System.Xml.Serialization;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Discovery.WebControls;

[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlRoot(Namespace = "urn:schemas-microsoft-com:DLPContentEditorWebPart")]
public sealed class DLPContentEditorWebPart : Microsoft.SharePoint.WebPartPages.WebPart
{
	private const string MisspellingTagName = "ContentSPOHiden";

	[DefaultValue("")]
	[WebPartStorage(Storage.Shared)]
	public string ContentShowBegin { get; set; }

	[DefaultValue("")]
	[WebPartStorage(Storage.Shared)]
	public string ContentShowEnd { get; set; }

	[DefaultValue("")]
	[WebPartStorage(Storage.Shared)]
	public string ContentSPOHidden { get; set; }

	protected override void OnPreRender(EventArgs e)
	{
		base.OnPreRender(e);
		CssRegistration.Register("dlcicons.css");
	}

	protected override void OnLoad(EventArgs e)
	{
		EnsureChildControls();
		base.OnLoad(e);
	}

	protected override void CreateChildControls()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(ContentShowBegin);
		if (!Microsoft.Office.RecordsManagement.Internal.Utility.IsSPOOrDlpEnableHybrid() && Microsoft.Office.RecordsManagement.Internal.Utility.IsMossEnterpriseEnabled())
		{
			stringBuilder.Append(ContentSPOHidden);
		}
		stringBuilder.Append(ContentShowEnd);
		ContentEditorWebPart contentEditorWebPart = new ContentEditorWebPart();
		contentEditorWebPart.ChromeType = PartChromeType.None;
		contentEditorWebPart.ChromeState = PartChromeState.Normal;
		XmlDocument xmlDocument = new XmlDocument();
		XmlElement xmlElement = xmlDocument.CreateElement("Content");
		xmlElement.InnerText = SPHttpUtility.HtmlDecode(stringBuilder.ToString());
		contentEditorWebPart.Content = xmlElement;
		Controls.Add(contentEditorWebPart);
	}

	public override void AfterDeserialize()
	{
		if (base.UnknownXmlElements.Count > 0)
		{
			XmlElement xmlElement = null;
			for (int num = base.UnknownXmlElements.Count - 1; num >= 0; num--)
			{
				xmlElement = base.UnknownXmlElements[num];
				if (string.Equals(xmlElement.Name, "ContentSPOHiden", StringComparison.OrdinalIgnoreCase))
				{
					ContentSPOHidden = xmlElement.InnerText;
					break;
				}
			}
		}
		base.AfterDeserialize();
	}
}
