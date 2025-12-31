using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Specifies the ID of the entry point &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt; that is used when rendering the navigation (footer) area of a mobile Web page. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobilePageNavigation : SPMobileComponent
{
	/// <summary>Gets the value of the ID attribute of the &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt; element that defines the rendering of the navigation (footer) area when the control is on the home page on a mobile Web site.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the ID of the template for the navigation area of the home page.</returns>
	public override string DefaultTemplateName => "MobileHomePageNavigation";

	/// <summary>Gets the value of the ID attribute of the &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt; element that defines the rendering of the navigation (footer) area when the control is not on the home page on a mobile Web site.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the ID of the template for the navigation (footer) area.</returns>
	public override string TemplateName
	{
		get
		{
			if (string.IsNullOrEmpty(base.TemplateName) || base.TemplateName == DefaultTemplateName)
			{
				string text = null;
				switch (PageType)
				{
				case PAGETYPE.PAGE_DIALOGVIEW:
					text = "MobileErrorPageNavigation";
					break;
				case PAGETYPE.PAGE_VIEW:
					text = "MobileViewNavigation";
					if (MobileContext.IsInSubFolder)
					{
						text += "WithFolder";
					}
					break;
				case PAGETYPE.PAGE_NEWFORM:
					text = "MobileNewFormNavigation";
					break;
				case PAGETYPE.PAGE_EDITFORM:
					text = "MobileEditFormNavigation";
					break;
				case PAGETYPE.PAGE_EDITFORMDIALOG:
					text = "MobileDeleteNavigation";
					break;
				case PAGETYPE.PAGE_DISPLAYFORM:
					text = "MobileDispFormNavigation";
					break;
				default:
					text = DefaultTemplateName;
					break;
				}
				base.TemplateName = text;
			}
			return base.TemplateName;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobilePageNavigation" /> class. </summary>
	public SPMobilePageNavigation()
	{
	}
}
