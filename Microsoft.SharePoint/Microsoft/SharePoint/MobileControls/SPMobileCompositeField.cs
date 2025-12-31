using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Specifies the ID of a <see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" /> for composite fields on mobile web sites.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobileCompositeField : SPMobileFieldMetaData
{
	/// <summary>Gets the ID of the <see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" />. </summary>
	/// <returns>A <see cref="T:System.String" /> representing the value of the ID attribute of a <see cref="T:Microsoft.SharePoint.WebControls.RenderingTemplate" /> element in the file MobileDefaultTemplates.ascx located in C:\\Program Files\Common Files\Microsoft Shared\web server extensions\12\TEMPLATE\CONTROLTEMPLATES.</returns>
	public override string DefaultTemplateName
	{
		get
		{
			if (Field is SPFieldLookup { AllowMultipleValues: not false } && IsForm && PageType != PAGETYPE.PAGE_DISPLAYFORM)
			{
				return "MobileMultiValueCompositeField";
			}
			return "MobileCompositeField";
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileCompositeField" /> class. </summary>
	public SPMobileCompositeField()
	{
	}
}
