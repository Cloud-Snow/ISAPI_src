using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Specifies the ID of the &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt; that is used when rendering the footer area of a mobile page or form other than the home page. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileListNavigation : SPMobileListTemplateSelector
{
	/// <summary>Gets the part of the &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt; ID that comes after the list template Type or Name.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the portion of the &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt; ID that comes after the list template Type or Name and the <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileTemplateSelector.ElementSeparator" /> character (an underscore, by default).</returns>
	public override string Suffix
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return base.Suffix + ElementSeparator + "Navigation";
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileListNavigation" /> class. </summary>
	public SPMobileListNavigation()
	{
	}
}
