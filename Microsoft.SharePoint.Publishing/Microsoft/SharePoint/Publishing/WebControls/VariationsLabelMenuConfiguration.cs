namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Provides various configurations for Label Menu control links.</summary>
public enum VariationsLabelMenuConfiguration
{
	/// <summary>Determines linking directly to peers of the current page. This is the default.</summary>
	LinkToPeers = 1,
	/// <summary>Determines linking to parent variation site of the current page.</summary>
	LinkToParent,
	/// <summary>Determines linking to the top site of the Variation hierarchy of the target.</summary>
	LinkToTopSite
}
