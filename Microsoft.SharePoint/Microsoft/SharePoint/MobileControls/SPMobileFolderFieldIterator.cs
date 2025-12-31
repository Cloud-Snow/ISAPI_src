using System;
using System.Security.Permissions;
using System.Web;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.MobileControls;

/// <summary>Renders the fields for a folder item by creating the controls for each field, subject to certain exclusions. </summary>
[AspNetHostingPermission(SecurityAction.InheritanceDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMobileFolderFieldIterator : SPMobileItemFieldIterator
{
	public override string DefaultTemplateName => "MobileFolderFieldIterator";

	/// <summary>Gets a value that indicates whether the specified <see cref="T:Microsoft.SharePoint.SPField" /> is excluded from the rendered fields.</summary>
	/// <returns>true if the field is excluded; otherwise, false. </returns>
	/// <param name="field">The <see cref="T:Microsoft.SharePoint.SPField" /> whose exclusionary status is reported.</param>
	protected override bool IsFormFieldExcluded(SPField field)
	{
		if (field == null)
		{
			throw new ArgumentNullException("field");
		}
		return !field.InternalName.Equals("FileLeafRef");
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileFolderFieldIterator" /> class. </summary>
	public SPMobileFolderFieldIterator()
	{
	}
}
