using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Linq;

/// <summary>Specifies that a property of a <see cref="T:Microsoft.SharePoint.Linq.DataContext" /> object represents a Windows SharePoint Services "14" list.</summary>
[AttributeUsage(AttributeTargets.Property | AttributeTargets.Field, AllowMultiple = false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ListAttribute : Attribute
{
	/// <summary>Gets or sets the name of the list.</summary>
	/// <returns>A <see cref="T:System.String" /> that represents the name of the list.</returns>
	public string Name { get; set; }

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Linq.ListAttribute" /> class.</summary>
	public ListAttribute()
	{
	}
}
