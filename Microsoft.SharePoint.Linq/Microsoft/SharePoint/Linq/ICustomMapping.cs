using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Linq;

/// <summary>Enables extension of the object-relational mapping system of the LINQ to SharePoint provider. </summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public interface ICustomMapping
{
	/// <summary>Assigns a field (column) to a property so that LINQ to SharePoint can read data from the field in the content database to the property that represents it.</summary>
	/// <param name="listItem">An <see cref="T:System.Object" /> that represents a list item and that can be cast to <see cref="T:Microsoft.SharePoint.SPListItem" />.</param>
	void MapFrom(object listItem);

	/// <summary>Assigns a property to a field (column) so that LINQ to SharePoint can save the value of the property to the field in the content database.</summary>
	/// <param name="listItem">An <see cref="T:System.Object" /> that represents a list item and that can be cast to <see cref="T:Microsoft.SharePoint.SPListItem" />.</param>
	void MapTo(object listItem);

	/// <summary>Resolves discrepancies in the values of one or more fields in a list item with respect to its current client value, its current value in the database, and its value when originally retrieved from the database.</summary>
	/// <param name="mode">A value that specifies the rule to use in resolving discrepancies.</param>
	/// <param name="originalListItem">An object that represents the values of the list item when it was originally retrieved from the content database by the client item and that can be cast to <see cref="T:Microsoft.SharePoint.SPListItem" />. </param>
	/// <param name="databaseListItem">An object that represents the current values of the list item in the database item and that can be cast to <see cref="T:Microsoft.SharePoint.SPListItem" />. </param>
	void Resolve(RefreshMode mode, object originalListItem, object databaseListItem);
}
