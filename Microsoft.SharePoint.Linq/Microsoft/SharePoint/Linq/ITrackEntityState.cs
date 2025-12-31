using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Linq;

/// <summary>Enables participation in the object tracking system of the LINQ to SharePoint provider.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ITrackEntityState
{
	/// <summary>Gets or sets a value that indicates the changed status of the entity.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.Linq.EntityState" /> value that indicates the changed status of an entity.</returns>
	EntityState EntityState { get; set; }
}
