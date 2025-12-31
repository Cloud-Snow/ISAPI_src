using System;
using System.Security.Permissions;
using System.Web.UI.WebControls.WebParts;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class CommunityPortalPage : Microsoft.SharePoint.WebPartPages.WebPartPage
{
	protected override void OnPreRender(EventArgs e)
	{
		SPRibbon current = SPRibbon.GetCurrent(Page);
		SPWebPartManager sPWebPartManager = WebPartManager.GetCurrentWebPartManager(Page) as SPWebPartManager;
		if (current != null && sPWebPartManager != null && sPWebPartManager.DisplayMode == WebPartManager.BrowseDisplayMode)
		{
			current.Visible = false;
			SPPageContentManager.RegisterStartupScript(Page, GetType(), "InitializeCommmunityPortalPageRibbon", "var ribbonElement = GetCachedElement('s4-ribbonrow');\r\n                    if (Boolean(ribbonElement))\r\n                    {\r\n                        ribbonElement.style.display = 'none';\r\n                    }");
		}
		else
		{
			current.Visible = true;
		}
		SPPageContentManager.RegisterStartupScript(Page, GetType(), "InitializeCommmunityPortalPage", "var sideNavBoxElement = GetCachedElement('sideNavBox');\r\n                if (Boolean(sideNavBoxElement))\r\n                {\r\n                    sideNavBoxElement.style.display = 'none';\r\n                }\r\n                var titleRowElement = GetCachedElement('s4-titlerow');\r\n                if (Boolean(titleRowElement))\r\n                {\r\n                    titleRowElement.style.height = '0px';\r\n                    titleRowElement.style.marginBottom = '0px';\r\n                    titleRowElement.style.marginTop = '0px';\r\n                    titleRowElement.style.paddingBottom = '0px';\r\n                    titleRowElement.style.paddingTop = '0px';\r\n                }\r\n                var bodyElement = GetCachedElement('s4-bodyContainer');\r\n                if (Boolean(bodyElement))\r\n                {\r\n                    bodyElement.style.paddingTop = '0px';\r\n                }\r\n                var contentBoxElement = GetCachedElement('contentBox');\r\n                if (Boolean(contentBoxElement))\r\n                {\r\n                    contentBoxElement.style.marginLeft = '0px';\r\n                    contentBoxElement.style.marginRight = '0px';\r\n                }\r\n                var contentRowElement = GetCachedElement('contentRow');\r\n                if (Boolean(contentRowElement))\r\n                {\r\n                    contentRowElement.style.paddingTop = '0px';\r\n                }\r\n                var titleAreaRowElement = GetCachedElement('titleAreaRow');\r\n                if (Boolean(titleAreaRowElement))\r\n                {\r\n                    titleAreaRowElement.style.display = 'none';\r\n                }");
		base.OnPreRender(e);
	}
}
