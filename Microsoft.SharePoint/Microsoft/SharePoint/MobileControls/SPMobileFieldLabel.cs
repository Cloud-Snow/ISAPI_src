using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders the label for a column value for a list item.  </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobileFieldLabel : SPMobileFieldMetaData
{
	/// <summary>Gets the ID of the <see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" /> template that defines how the field label is rendered. </summary>
	/// <returns>A <see cref="T:System.String" /> that represents the value of the ID attribute of a <see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" /> element in the file MobileDefaultTemplates.ascx, which is located in C:\Program Files\Common Files\Microsoft Shared\web server extensions\12\TEMPLATE\CONTROLTEMPLATES.  </returns>
	public override string DefaultTemplateName
	{
		get
		{
			bool flag = PageType == PAGETYPE.PAGE_NEWFORM || PageType == PAGETYPE.PAGE_EDITFORM;
			if (!base.Required || !flag)
			{
				return "MobileDefaultFieldLabel";
			}
			return "MobileRequiredFieldLabel";
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileFieldLabel" /> class. </summary>
	public SPMobileFieldLabel()
	{
	}
}
