using System;
using System.Globalization;
using System.Security.Permissions;
using System.Web.UI;
using System.Web.UI.WebControls;
using Microsoft.SharePoint.Publishing.Internal;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
internal sealed class SiteLaunchControl : WebControl
{
	private const string SiteLaunchOnlineImage = "sitelaunchsharedanonymously.png";

	private const string SiteLaunchOfflineImage = "sitelaunchunshared.png";

	private const string OnlineImageKey = "sitelaunchsharedanonymously";

	private const string OfflineImageKey = "sitelaunchunshared";

	protected override void OnPreRender(EventArgs e)
	{
		InitSiteLaunchRibbon();
		base.OnPreRender(e);
	}

	protected override void RenderContents(HtmlTextWriter writer)
	{
		SPRibbon current = SPRibbon.GetCurrent(Page);
		if (current != null && SPContext.Current.Web.DoesUserHavePermissions(SPBasePermissions.ManageWeb))
		{
			bool flag = SPContext.Current.Web.AnonymousState == SPWeb.WebAnonymousState.On;
			string text = (flag ? Resources.GetString("SmallBusinessWebsiteAccessControlMakePrivateDialogTitle") : Resources.GetString("SmallBusinessWebsiteAccessControlMakePublicDialogTitle"));
			string text2 = (flag ? Resources.GetString("SmallBusinessWebsiteAccessControlPublicDialogDescription") : Resources.GetString("SmallBusinessWebsiteAccessControlPrivateDialogDescription"));
			string text3 = "/" + SPUtility.ContextLayoutsFolder + "/images/";
			string text4 = (flag ? SPUtility.GetThemedImageUrl(text3 + "sitelaunchsharedanonymously.png", "sitelaunchsharedanonymously") : SPUtility.GetThemedImageUrl(text3 + "sitelaunchunshared.png", "sitelaunchunshared"));
			writer.Write("<a id=\"site_launch_button\" title=\"" + text2 + "\" class=\"ms-promotedActionButton\" href=\"#\" onclick=\"javascript:ToggleSBWSiteAccessControl();return false;\" >");
			writer.Write("<img class=\"ms-promotedActionButton-icon\" src=\"" + text4 + "\" alt=\"" + text + "\"/>");
			writer.Write("<span class=\"ms-promotedActionButton-text\">" + text + "</span>");
			writer.Write("</a>");
		}
		base.RenderContents(writer);
	}

	private void InitSiteLaunchRibbon()
	{
		SPRibbon current = SPRibbon.GetCurrent(Page);
		if (current != null && SPContext.Current.Web.DoesUserHavePermissions(SPBasePermissions.ManageWeb))
		{
			int num = ((SPContext.Current.Web.AnonymousState != SPWeb.WebAnonymousState.Disabled) ? 1 : 0);
			string script = string.Format(CultureInfo.InvariantCulture, "function OpenAccessControlPopUp()\r\n\t\t        {{\r\n\t\t\t        if (_spPageContextInfo.webServerRelativeUrl != null) \r\n                    {{\r\n\t\t\t            var siteurl = _spPageContextInfo.webServerRelativeUrl;\r\n\t\t\t            if (siteurl.charAt(siteurl.length - 1) != '/') \r\n                        {{\r\n\t\t\t\t            siteurl = siteurl + '/';\r\n\t\t\t            }}\r\n\t\t\t        }}\r\n\t\t\t        if ({0} == '1')\r\n\t\t\t        {{\r\n\t\t\t\t        OpenPopUpPage(siteurl + '_layouts/15/websiteaccesscontroldialog.aspx?stage=makeprivate',function(){{RefreshSBWSiteAccessControl('1');}}); \r\n\t\t\t        }}\r\n\t\t\t        else\r\n\t\t\t        {{\r\n\t\t\t\t        OpenPopUpPage(siteurl + '_layouts/15/websiteaccesscontroldialog.aspx?stage=draft',function(){{RefreshSBWSiteAccessControl('0');}}); \r\n\t\t\t        }}\r\n\t\t        }}\r\n\t\t        function RefreshSBWSiteAccessControl(sbwFlag)\r\n\t\t        {{\r\n\t\t\t        if (typeof(g_sbwSiteLaunchRibbonFlag) != 'undefined' && sbwFlag != g_sbwSiteLaunchRibbonFlag)\r\n\t\t\t        {{\r\n\t\t\t\t        location.reload(true);\r\n\t\t\t        }}\r\n\t\t        }}\r\n\r\n\t\t        function ToggleSBWSiteAccessControl() \r\n\t\t        {{\t\t\t\r\n\t\t\t\t    EnsureScriptFunc('callout.js', 'Callout', function()\r\n\t\t\t\t    {{\r\n                        var sbwControl = document.getElementById('site_launch_button');\r\n\t\t\t            if (sbwControl == null)\r\n\t\t\t            {{\r\n\t\t\t\t            return;\t\r\n\t\t\t            }}\r\n\t\t\t\t\t    var accessControlCallout = CalloutManager.getFromLaunchPointIfExists(sbwControl);\r\n\t\t\t\t\t    if (accessControlCallout == null)\r\n\t\t\t\t\t    {{\r\n\t\t\t\t\t\t    var calloutContent=[];\r\n\t\t\t\t\t\t    if ({0} == '1')\r\n\t\t\t\t\t\t    {{\r\n\t\t\t\t\t\t\t    calloutContent.push('<div id=\"sbwCallOutDiv\"><h2 class=\"ms-dlg-heading\">{1}</h2><p>{2}</p></div>');\r\n\t\t\t\t\t\t    }}\r\n\t\t\t\t\t\t    else\r\n\t\t\t\t\t\t    {{\r\n\t\t\t\t\t\t\t    calloutContent.push('<div id=\"sbwCallOutDiv\"><h2 class=\"ms-dlg-heading\">{3}</h2><p>{4}</p></div>');\r\n\t\t\t\t\t\t    }}\r\n\t\t\t\t\t\t    accessControlCallout = CalloutManager.createNew({{\r\n\t\t\t\t\t\t\t    launchPoint: sbwControl,\r\n\t\t\t\t\t\t\t    ID: 'CallOut_SBW_AccessControl',\r\n\t\t\t\t\t\t\t    openOptions : {{ event: 'none', showCloseButton: true, closeCalloutOnBlur: true }},\r\n                                contentWidth: 400, \r\n\t\t\t\t\t\t\t    content: calloutContent.join('')\r\n\t\t\t\t\t\t    }});\r\n\t\t\t\t\t\t    if ({0} == '1')\r\n\t\t\t\t\t\t    {{\r\n\t\t\t\t\t\t\t    accessControlCallout.addAction(\r\n\t\t\t\t\t\t\t\t    new CalloutAction({{\r\n\t\t\t\t\t\t\t\t\t    text:'{5}',\r\n\t\t\t\t\t\t\t\t\t    onClickCallback:OpenAccessControlPopUp\r\n\t\t\t\t\t\t\t\t    }})\r\n\t\t\t\t\t\t\t    );\r\n\t\t\t\t\t\t    }}\r\n\t\t\t\t\t\t    else \r\n\t\t\t\t\t\t    {{\r\n\t\t\t\t\t\t\t    accessControlCallout.addAction(\r\n\t\t\t\t\t\t\t\t    new CalloutAction({{\r\n\t\t\t\t\t\t\t\t\t    text: '{6}',\r\n\t\t\t\t\t\t\t\t\t    onClickCallback:OpenAccessControlPopUp\r\n\t\t\t\t\t\t\t\t    }})\r\n\t\t\t\t\t\t\t    );\r\n\t\t\t\t\t\t    }}\r\n\t\t\t\t\t    }}\r\n\t\t\t\t\t    accessControlCallout.toggle();\r\n\t\t\t\t    }});\r\n\r\n\t\t        }}", num, SPHttpUtility.EcmaScriptStringLiteralEncode(Resources.GetString("SmallBusinessWebsiteAccessControlCallOutPublicStatusText")), SPHttpUtility.EcmaScriptStringLiteralEncode(Resources.GetString("SmallBusinessWebsiteAccessControlPublicDialogDescription")), SPHttpUtility.EcmaScriptStringLiteralEncode(Resources.GetString("SmallBusinessWebsiteAccessControlCallOutPrivateStatusText")), SPHttpUtility.EcmaScriptStringLiteralEncode(Resources.GetString("SmallBusinessWebsiteAccessControlPrivateDialogDescription")), SPHttpUtility.EcmaScriptStringLiteralEncode(Resources.GetString("SmallBusinessWebsiteAccessControlMakePrivateDialogTitle")), SPHttpUtility.EcmaScriptStringLiteralEncode(Resources.GetString("SmallBusinessWebsiteAccessControlMakePublicDialogTitle")));
			SPPageContentManager.RegisterStartupScript(Page, typeof(SmallBusinessWebsiteConsoleAction), "SBWSiteLaunchRibbonFlag", script);
		}
	}
}
