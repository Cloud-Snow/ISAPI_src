namespace Microsoft.SharePoint.Linq;

/// <summary>Specifies how an <see cref="T:Microsoft.SharePoint.Linq.EntityRef`1" />, <see cref="T:Microsoft.SharePoint.Linq.EntitySet`1" />, or <see cref="T:Microsoft.SharePoint.Linq.LookupList`1" /> changes.</summary>
public enum AssociationChangedState
{
	None,
	/// <summary>A child entity is added.</summary>
	Added,
	/// <summary>A child entity is removed.</summary>
	Removed
}
