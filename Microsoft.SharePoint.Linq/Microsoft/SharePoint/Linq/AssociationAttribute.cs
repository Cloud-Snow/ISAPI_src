using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Linq;

/// <summary>Specifies that the property (mapped to a list field) has an association to another list, such as when the property is mapped to a lookup field.</summary>
[AttributeUsage(AttributeTargets.Property | AttributeTargets.Field, AllowMultiple = false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class AssociationAttribute : DataAttribute
{
	/// <summary>Gets or sets the directionality of the association and whether it is single-valued or multi-valued.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Linq.AssociationType" /> that specifies the directionality of the association and whether it is single-valued or multi-valued.</returns>
	public AssociationType MultivalueType { get; set; }

	/// <summary>Gets or sets the name of the target list.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the target list.</returns>
	public string List { get; set; }

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Linq.AssociationAttribute" /> class.</summary>
	public AssociationAttribute()
	{
	}
}
