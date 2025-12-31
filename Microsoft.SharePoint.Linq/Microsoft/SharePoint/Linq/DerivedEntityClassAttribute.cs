using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Linq;

/// <summary>Identifies a class that derives from the class to which the attribute is applied.</summary>
[AttributeUsage(AttributeTargets.Class, AllowMultiple = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class DerivedEntityClassAttribute : Attribute
{
	/// <summary>Gets or sets the type of the derived class.</summary>
	/// <returns>A <see cref="T:System.Type" /> that represents the type of the derived class.</returns>
	public Type Type { get; set; }

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Linq.DerivedEntityClassAttribute" /> class.</summary>
	public DerivedEntityClassAttribute()
	{
	}
}
