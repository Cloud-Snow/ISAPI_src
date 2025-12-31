using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Specifies a template for rendering the fields of a list item or folder.</summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPMobileListFieldIterator : SPMobileComponent
{
	/// <summary>Gets the name of the template to be used in rendering the fields.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name of the template to be used in rendering the fields. </returns>
	public override string TemplateName
	{
		get
		{
			bool flag = IsFolderItem();
			if (IsView)
			{
				if (!flag)
				{
					return "MobileItemIterator";
				}
				return "MobileFolderIterator";
			}
			if (IsForm)
			{
				if (PageType == PAGETYPE.PAGE_DISPLAYFORM)
				{
					if (!flag)
					{
						return "MobileDisplayItemContents";
					}
					return "MobileDisplayFolderContents";
				}
				if (!flag)
				{
					return "MobileItemContents";
				}
				return "MobileFolderContents";
			}
			return base.TemplateName;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileListFieldIterator" /> class. </summary>
	public SPMobileListFieldIterator()
	{
	}
}
