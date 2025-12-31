using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Linq;

/// <summary>Specifies that the property maps to a field (column) that was removed from the parent content type.</summary>
[AttributeUsage(AttributeTargets.Property, AllowMultiple = false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class RemovedColumnAttribute : Attribute
{
	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Linq.RemovedColumnAttribute" /> class.</summary>
	public RemovedColumnAttribute()
	{
	}
}
