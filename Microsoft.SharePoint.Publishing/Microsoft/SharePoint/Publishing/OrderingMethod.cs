namespace Microsoft.SharePoint.Publishing;

/// <summary>Options that specify how navigation items are ordered.</summary>
public enum OrderingMethod
{
	/// <summary>Sort all node types automatically, and group pages after other types.</summary>
	Automatic,
	/// <summary>Sort all types except pages manually. If pages are included, sort them automatically and group them after all other types.</summary>
	ManualWithAutomaticPageSorting,
	/// <summary>Sort all types manually.</summary>
	Manual
}
