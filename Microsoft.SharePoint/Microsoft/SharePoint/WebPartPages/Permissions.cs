namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Specifies the value of the Permissions property of the <see cref="T:Microsoft.SharePoint.WebPartPages.WebPart" /> class.</summary>
public enum Permissions
{
	/// <summary>All properties can be modified.</summary>
	AllProperties,
	/// <summary>Only personal view properties can be modified.</summary>
	PersonalProperties,
	/// <summary>No properties can be modified. </summary>
	None
}
