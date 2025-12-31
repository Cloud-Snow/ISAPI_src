using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Specifies, for a particular Web type (BLOG or STS, or a custom Web type), the ID of the &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt; that is used when rendering the header area of a mobile home page. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobileWebTitle : SPMobileWebTemplateSelector
{
	/// <summary>Gets the part of the &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt;'s ID that comes after the site type name (or ID number).</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the portion of the &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt;'s ID that comes after the name (or ID number) of the type of site and the <see cref="P:Microsoft.SharePoint.MobileControls.SPMobileTemplateSelector.ElementSeparator" /> character (an underscore, by default).</returns>
	public override string Suffix
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return base.Suffix + ElementSeparator + "Title";
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileWebTitle" /> class. </summary>
	public SPMobileWebTitle()
	{
	}
}
