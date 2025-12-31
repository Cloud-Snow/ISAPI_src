using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Linq;

/// <summary>Identifies what new columns are mapped with the <see cref="M:Microsoft.SharePoint.Linq.ICustomMapping.MapFrom(System.Object)" /> method that is decorated with the attribute.</summary>
[AttributeUsage(AttributeTargets.Method, AllowMultiple = false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class CustomMappingAttribute : Attribute
{
	/// <summary>Gets or sets the internal names of new columns that have been added to a list after a solution based on a LINQ to SharePoint object-relational mapping of the list was deployed.</summary>
	/// <returns>An array of <see cref="T:System.String" />s that identify the columns by their internal names.</returns>
	public string[] Columns { get; set; }

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Linq.CustomMappingAttribute" /> class.</summary>
	public CustomMappingAttribute()
	{
	}
}
