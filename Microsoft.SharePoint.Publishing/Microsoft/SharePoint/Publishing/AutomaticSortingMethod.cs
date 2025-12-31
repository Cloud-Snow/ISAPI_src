namespace Microsoft.SharePoint.Publishing;

/// <summary>Provides options that specify which property to use when automatically sorting navigation items.</summary>
public enum AutomaticSortingMethod
{
	/// <summary>Sort items alphabetically by title.</summary>
	Title,
	/// <summary>Sort items by time of creation.</summary>
	CreatedDate,
	/// <summary>Sort items by time of last modification.</summary>
	LastModifiedDate
}
