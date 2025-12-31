using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Publishing.Internal.WebControls;
using Microsoft.SharePoint.Publishing.Mobile;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Publishing.Internal.CodeBehind;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public class DesignChannels : DesignPage
{
	protected XsltListViewWebPart channelListWP;

	protected EncodedLiteral designChannelsText;

	protected override void OnInit(EventArgs e)
	{
		base.OnInit(e);
		ComponentRibbonHelper.RegisterHtmlDesignerClientScript(Page);
		base.SubTitle = Resources.GetString("HtmlDesignManagerChannelsTitle");
	}

	protected override void OnLoad(EventArgs e)
	{
		base.OnLoad(e);
		listGallery = Microsoft.SharePoint.Publishing.Mobile.Utilities.GetMobileChannelsList(base.Site.RootWeb);
		SPView view = null;
		string viewId = null;
		GetGalleryView("HtmlDesignViewNameAllDeviceChannelsSimpleListing", out view, out viewId);
		string text = SPUtility.ConcatUrls(base.Site.ServerRelativeUrl, "DeviceChannels/NewForm.aspx");
		string callbackScript = string.Format(CultureInfo.InvariantCulture, "designSiteRefreshView('{0}');", new object[1] { viewId });
		string text2 = SPUtility.ConcatUrls(base.Site.ServerRelativeUrl, "DeviceChannels/");
		designChannelsText.Text = string.Format(CultureInfo.InvariantCulture, HttpContext.GetGlobalResourceObject("cms", "htmldesignpage_channelsdescription", CultureInfo.CurrentUICulture).ToString(), text, DesignPage.GetLinkAsPopUpPage(text, callbackScript, maximizeDialog: false), HttpContext.GetGlobalResourceObject("cms", "htmldesignpage_channelscreatenewchanneltooltip", CultureInfo.CurrentUICulture).ToString(), text2, HttpContext.GetGlobalResourceObject("cms", "htmldesignpage_channelseditorreordertooltip", CultureInfo.CurrentUICulture).ToString());
		DesignPage.ConfigureXlvWebPart(channelListWP, listGallery, view);
	}
}
