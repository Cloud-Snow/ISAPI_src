using System;
using System.Security.Permissions;
using System.Web;

namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Specifies the caption displayed in the property pane for a Web Part's custom property. If you don't specify this attribute, the actual property name will be displayed in the property pane.</summary>
[AspNetHostingPermission(SecurityAction.LinkDemand, Level = AspNetHostingPermissionLevel.Minimal)]
[AttributeUsage(AttributeTargets.Property)]
public sealed class FriendlyNameAttribute : Attribute
{
	private string propertyName;

	/// <summary>Gets the caption displayed in the property pane for a Web Part's custom property. </summary>
	/// <returns>The friendly name of the Web Part's custom property.</returns>
	public string FriendlyName => propertyName;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.WebPartPages.FriendlyNameAttribute" /> class.</summary>
	/// <param name="name">The property name.</param>
	public FriendlyNameAttribute(string name)
	{
		propertyName = name;
	}
}
