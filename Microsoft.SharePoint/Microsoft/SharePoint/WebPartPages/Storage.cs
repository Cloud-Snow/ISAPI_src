namespace Microsoft.SharePoint.WebPartPages;

/// <summary>Specifies the value for the <see cref="T:Microsoft.SharePoint.WebPartPages.WebPartStorageAttribute" /> class.</summary>
public enum Storage
{
	/// <summary>The property will not be stored. </summary>
	None,
	/// <summary>The property will be stored on a per user basis. </summary>
	Personal,
	/// <summary>The property will be stored with the same value for all users. Typically only the administrator can set this property. </summary>
	Shared
}
