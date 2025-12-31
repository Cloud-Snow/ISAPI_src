using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Linq;

/// <summary>Specifies that the property is mapped to a field (column) in a Windows SharePoint Services "14" list.</summary>
[AttributeUsage(AttributeTargets.Property | AttributeTargets.Field, AllowMultiple = false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ColumnAttribute : DataAttribute
{
	/// <summary>Gets or sets a value that indicates whether the field (column) is required to have a value.</summary>
	/// <returns>true, if the field must have a value; false otherwise.</returns>
	public bool Required { get; set; }

	/// <summary>Gets or sets the type of the field.</summary>
	/// <returns>A case-sensitive <see cref="T:System.String" /> that represents the type of the data in the field.</returns>
	public string FieldType { get; set; }

	/// <summary>Gets or sets a value that indicates whether the property represents the Id of the list item that provides the value for the property that represents the looked-up value. </summary>
	/// <returns>true, if the property represents the Id of the same item in the lookup target list that provides the value for the Lookup field; false otherwise.</returns>
	public bool IsLookupId { get; set; }

	/// <summary>Gets or sets a value that indicates whether this field is a lookup field value.</summary>
	/// <returns>true, if the field is a lookup field; false otherwise.</returns>
	public bool IsLookupValue { get; set; }

	public bool IsCalculated { get; set; }

	/// <summary>Initializes an instance of the <see cref="T:Microsoft.SharePoint.Linq.ColumnAttribute" /> class.</summary>
	public ColumnAttribute()
	{
	}
}
