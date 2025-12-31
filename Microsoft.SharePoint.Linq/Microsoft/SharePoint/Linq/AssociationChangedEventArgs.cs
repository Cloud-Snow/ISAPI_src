using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Linq;

/// <summary>Provides data for the OnChanged event of <see cref="T:Microsoft.SharePoint.Linq.EntityRef`1" />, <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" />, or <see cref="T:Microsoft.SharePoint.Linq.LookupList`1" />.</summary>
/// <typeparam name="T">The type of the the entity involved in the change.</typeparam>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class AssociationChangedEventArgs<T> : EventArgs
{
	/// <summary>Gets the entity involved in the change.</summary>
	/// <returns>A T that represents the entity involved in the change.</returns>
	public T Item { get; private set; }

	/// <summary>Gets the type of change.</summary>
	/// <returns>An  <see cref="T:Microsoft.SharePoint.Linq.AssociationChangedState" /> that specifies the type of change.</returns>
	public AssociationChangedState State { get; private set; }

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Linq.AssociationChangedEventArgs`1" /> class.</summary>
	/// <param name="item">The entity involved in the change.</param>
	/// <param name="state">An object that specifies the type of change.</param>
	public AssociationChangedEventArgs(T item, AssociationChangedState state)
	{
		Item = item;
		State = state;
	}
}
