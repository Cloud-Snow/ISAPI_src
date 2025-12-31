using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Linq;

/// <summary>Specifies that the class maps to a Windows SharePoint Services "14" content type.</summary>
[AttributeUsage(AttributeTargets.Class, AllowMultiple = false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ContentTypeAttribute : Attribute
{
	/// <summary>Gets or sets the ID of the content type.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the ID of the content type.</returns>
	public string Id { get; set; }

	/// <summary>Gets or sets the name of the content type.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name of the content type.</returns>
	public string Name { get; set; }

	/// <summary>Gets or sets the name of the list to which the content type is scoped if, and only if, it is a list-scoped content type.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name of the list.</returns>
	public string List { get; set; }

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Linq.ContentTypeAttribute" /> class.</summary>
	public ContentTypeAttribute()
	{
	}
}
