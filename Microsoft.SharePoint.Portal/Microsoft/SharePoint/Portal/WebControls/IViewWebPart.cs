using System;
using System.Collections.Generic;
using System.ComponentModel;
using System.Globalization;
using System.Reflection;
using System.Security.Permissions;
using System.Web;
using System.Web.UI;
using System.Web.UI.HtmlControls;
using System.Web.UI.WebControls.WebParts;
using System.Xml.Serialization;
using Microsoft.Office.Server.ApplicationRegistry.Infrastructure;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("This web part is deprecated.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[ToolboxData("<{0}:IViewWebPart runat=server></{0}:IViewWebPart>")]
[XmlRoot(Namespace = "IViewWebPart")]
public class IViewWebPart : Microsoft.SharePoint.WebPartPages.WebPart, IDesignTimeHtmlProvider
{
	private const string defaultValue = "";

	private const string RemoveProgressImageScriptName = "RemoveProgressImage";

	private const string RemoveProgressImageScript = "\r\n             function RemoveProgressImage(divId)\r\n             {                \r\n                 var div = document.getElementById(divId);\r\n                 if (div != null)\r\n                 {\r\n                    var parent = (div.parentNode)?div.parentNode:div.parentElement;\r\n                    parent.removeChild(div);\r\n                 }                \r\n\r\n             }\r\n        ";

	private string sapProducerName;

	private string sapSeverLocation;

	private string iViewLocation;

	private IViewMode mode;

	[Browsable(false)]
	[DefaultValue("")]
	[WebPartStorage(Storage.Personal)]
	public string SAPProducerName
	{
		get
		{
			return sapProducerName;
		}
		set
		{
			sapProducerName = value;
		}
	}

	[Browsable(false)]
	[DefaultValue("")]
	[WebPartStorage(Storage.Personal)]
	public string SAPSeverLocation
	{
		get
		{
			return sapSeverLocation;
		}
		set
		{
			sapSeverLocation = value;
		}
	}

	[Browsable(false)]
	[DefaultValue("")]
	[WebPartStorage(Storage.Personal)]
	public string IViewLocation
	{
		get
		{
			return iViewLocation;
		}
		set
		{
			iViewLocation = value;
		}
	}

	private string IViewUrl
	{
		get
		{
			string text = IViewLocation;
			if (mode == IViewMode.Personalize)
			{
				text = text.Replace("portal/prtroot", "portal/prtmode/edit/prtroot");
			}
			return text;
		}
	}

	public IViewWebPart()
	{
		base.PreRender += RegisterIViewScripts;
	}

	private void RegisterIViewScripts(object sender, EventArgs e)
	{
		if (!SPPageContentManager.IsClientScriptBlockRegistered(Page, "RemoveProgressImage"))
		{
			SPPageContentManager.RegisterClientScriptBlock(Page, Page.GetType(), "RemoveProgressImage", "\r\n             function RemoveProgressImage(divId)\r\n             {                \r\n                 var div = document.getElementById(divId);\r\n                 if (div != null)\r\n                 {\r\n                    var parent = (div.parentNode)?div.parentNode:div.parentElement;\r\n                    parent.removeChild(div);\r\n                 }                \r\n\r\n             }\r\n        ");
		}
	}

	[Obfuscation(Exclude = true, Feature = "renaming", StripAfterObfuscation = true)]
	internal static void RegisterDataPoints()
	{
		if (IsIViewsInSKU())
		{
			SQM.SetDpValue(SQMDP.DATAID_IVIEWSERVERS, IViewConfigurationToolPart.ServerCount);
		}
	}

	private static bool IsIViewsInSKU()
	{
		return BdcSQMLogger.IsBDCInSKU();
	}

	private void PersonalizeMenuItemClicked(object sender, EventArgs args)
	{
		mode = IViewMode.Personalize;
	}

	private void ViewMenuItemClicked(object sender, EventArgs args)
	{
		mode = IViewMode.Regular;
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override void CreateWebPartMenu()
	{
		base.CreateWebPartMenu();
		if (IsConfigured())
		{
			MenuItem menuItem = new MenuItem(IViewDisplayStrings.PersonalizeMenuText, ID + "_PersonalizeMenu", PersonalizeMenuItemClicked);
			base.WebPartMenu.MenuItems.Add(menuItem);
			MenuItem menuItem2 = new MenuItem(IViewDisplayStrings.ViewMenuText, ID + "_ViewMenu", ViewMenuItemClicked);
			base.WebPartMenu.MenuItems.Add(menuItem2);
		}
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override ToolPart[] GetToolParts()
	{
		return new ToolPart[3]
		{
			new IViewConfigurationToolPart(),
			new WebPartToolPart(),
			new CustomPropertyToolPart()
		};
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	protected override void Render(HtmlTextWriter writer)
	{
		if (!IsConfigured())
		{
			RenderMessage(ConstructConfigurationErrorMessage(), writer, MessageKind.Informative, encode: false);
			return;
		}
		string text = ResourceFilePath.LayoutsPageUrlWithSubWeb("IViewHost.aspx");
		string text2 = IViewUtility.Format("{0}={1}", "SAPHostName", SAPProducerName);
		string text3 = IViewUtility.Format("{0}={1}", "IViewUrl", IViewUrl);
		string srcUrl = IViewUtility.Format("{0}?{1}&{2}", text, text2, text3);
		CreateDisplayControls(srcUrl);
		RenderChildren(writer);
	}

	private string ConstructConfigurationErrorMessage()
	{
		string result = IViewDisplayStrings.ConfigurationError;
		if (!base.DesignMode)
		{
			WebPartManager webPartManager = base.WebPartManager;
			if (webPartManager == null && Page != null)
			{
				webPartManager = WebPartManager.GetCurrentWebPartManager(Page);
			}
			if (webPartManager != null && webPartManager.DisplayMode.AllowPageDesign)
			{
				result = ((base.Zone == null) ? WCUtil.Text(LocStringId.IView_DeprecatedText) : GetEditWebPartLink());
			}
		}
		return result;
	}

	private void RenderMessage(string message, HtmlTextWriter writer, MessageKind messageKind, bool encode)
	{
		if (writer != null && !string.IsNullOrEmpty(message))
		{
			MessagePanel messagePanel = new MessagePanel();
			messagePanel.SuppressNonErrorMessagesInViewMode = false;
			Controls.Add(messagePanel);
			messagePanel.AddMessage(messageKind, encode, message);
			messagePanel.RenderControl(writer);
			Controls.Remove(messagePanel);
		}
	}

	private bool IsConfigured()
	{
		if (string.IsNullOrEmpty(SAPSeverLocation) || string.IsNullOrEmpty(IViewLocation))
		{
			return false;
		}
		Dictionary<string, SAPProducer> producers = IViewConfigurationToolPart.Producers;
		if (producers.ContainsKey(SAPProducerName))
		{
			SAPProducer sAPProducer = producers[SAPProducerName];
			return string.Equals(SAPSeverLocation, sAPProducer.ServerUrl, StringComparison.OrdinalIgnoreCase);
		}
		return false;
	}

	private void CreateDisplayControls(string srcUrl)
	{
		string text = IViewUtility.Format("{0}{1}", "PlaceHolderDiv", ClientID);
		HtmlGenericControl htmlGenericControl = new HtmlGenericControl(HtmlConstants.Div);
		htmlGenericControl.Attributes.Add(HtmlConstants.Id, text);
		htmlGenericControl.Attributes.Add(HtmlConstants.Align, HtmlConstants.Center);
		Controls.Add(htmlGenericControl);
		htmlGenericControl.Controls.Add(new LiteralControl(HtmlConstants.BRTag));
		string text2 = IViewUtility.Format("{0}{1}{2}", HtmlConstants.BTagStart, IViewDisplayStrings.WebPartLoadInProgress, HtmlConstants.BTagEnd);
		htmlGenericControl.Controls.Add(new LiteralControl(text2));
		htmlGenericControl.Controls.Add(new LiteralControl(HtmlConstants.BRTag));
		string resourceFileUrl = ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "CRPERSPC.GIF");
		HtmlGenericControl htmlGenericControl2 = new HtmlGenericControl(HtmlConstants.Img);
		htmlGenericControl2.Attributes.Add(HtmlConstants.Src, resourceFileUrl);
		htmlGenericControl.Controls.Add(htmlGenericControl2);
		htmlGenericControl.Controls.Add(new LiteralControl(HtmlConstants.BRTag));
		HtmlGenericControl htmlGenericControl3 = new HtmlGenericControl(HtmlConstants.Div);
		Controls.Add(htmlGenericControl3);
		HtmlGenericControl htmlGenericControl4 = new HtmlGenericControl(HtmlConstants.IFrame);
		string value = IViewUtility.Format("{0}{1}", HtmlConstants.IFrame, ClientID);
		htmlGenericControl4.Attributes.Add(HtmlConstants.Id, value);
		htmlGenericControl4.Attributes.Add(HtmlConstants.Name, value);
		htmlGenericControl4.Attributes.Add(HtmlConstants.FrameBorder, "0");
		htmlGenericControl4.Attributes.Add(HtmlConstants.Width, "100%");
		htmlGenericControl4.Attributes.Add(HtmlConstants.Height, "100%");
		string value2 = IViewUtility.Format("{0}('{1}');", "RemoveProgressImage", text);
		htmlGenericControl4.Attributes.Add(HtmlConstants.OnLoad, value2);
		htmlGenericControl4.Attributes.Add(HtmlConstants.Src, srcUrl);
		htmlGenericControl3.Controls.Add(htmlGenericControl4);
	}

	private string GetEditWebPartLink()
	{
		return string.Format(CultureInfo.CurrentCulture, IViewDisplayStrings.SelectSAPServer, new object[1] { ToolPane.GetShowToolPaneEvent(this, WebPartManager.EditDisplayMode) });
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public string GetDesignTimeHtml()
	{
		if (!IsConfigured())
		{
			return ConstructConfigurationErrorMessage();
		}
		return StringResourceManager.GetString(LocStringId.IView_DesignTimeText);
	}
}
