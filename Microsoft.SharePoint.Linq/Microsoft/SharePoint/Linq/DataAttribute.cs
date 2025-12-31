using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Linq;

/// <summary>Provides two optional properties commonly used by attributes on properties (of entity classes) that are mapped to list fields (columns) or list properties.</summary>
[AttributeUsage(AttributeTargets.Property | AttributeTargets.Field, AllowMultiple = false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class DataAttribute : Attribute
{
	/// <summary>Gets or sets the internal name of the list field (column) or list property. </summary>
	/// <returns>A <see cref="T:System.String" /> that identifies the name of the field or property.</returns>
	public string Name { get; set; }

	/// <summary>Gets or sets the field member of the entity class that stores the value of the property to which the attribute is applied.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name of the field member.</returns>
	public string Storage { get; set; }

	/// <summary>Gets or sets a value that indicates whether the column on the list is read-only.</summary>
	/// <returns>true, if the column is read-only; otherwise, false.</returns>
	public bool ReadOnly { get; set; }

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Linq.DataAttribute" /> class.</summary>
	protected DataAttribute()
	{
	}
}
