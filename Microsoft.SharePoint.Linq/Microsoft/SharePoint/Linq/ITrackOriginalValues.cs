using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Linq;

/// <summary>Enables implementing classes to store a dictionary of changed properties and their original values.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ITrackOriginalValues
{
	/// <summary>Gets a dictionary of the changed properties of the entity object and the values they had when they were last retrieved from the database.</summary>
	/// <returns>A <see cref="T:System.Collections.Generic.IDictionary`2" /> that itemizes the names of changed properties and their original values.</returns>
	IDictionary<string, object> OriginalValues { get; }
}
