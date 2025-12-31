namespace Microsoft.SharePoint.Deployment;

/// <summary>Specifies the scope of descendants that are exported to the content migration package (.cmp) file, or that no descendants are exported.</summary>
public enum SPIncludeDescendants
{
	/// <summary>Specifies that no descendants of the parent object are exported.</summary>
	None,
	/// <summary>Specifies that only the direct descendants of the parent object are exported.</summary>
	Content,
	/// <summary>Specifies that all descendants of the parent object, including nested generations, are exported.</summary>
	All
}
