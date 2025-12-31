using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Specifies the &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt; that renders a field on a mobile list view or form.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobileListFieldRendering : SPMobileComponent
{
	/// <summary>Gets the name of the &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt; that renders a field on a form or list view page.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name of the &lt;<see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />&gt; that renders a field on a form or list view.</returns>
	public override string DefaultTemplateName
	{
		get
		{
			string result = string.Empty;
			if (IsView)
			{
				result = "MobileListFieldViewRendering";
			}
			else if (IsForm)
			{
				result = "MobileListFieldFormRendering";
			}
			return result;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileListFieldRendering" /> class. </summary>
	public SPMobileListFieldRendering()
	{
	}
}
