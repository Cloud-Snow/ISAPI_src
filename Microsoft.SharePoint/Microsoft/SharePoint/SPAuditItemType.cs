namespace Microsoft.SharePoint;

/// <summary>Specifies the types of object that can be audited.</summary>
public enum SPAuditItemType
{
	/// <summary>A document in a document library (represented by an <see cref="T:Microsoft.SharePoint.SPListItem" /> object).</summary>
	Document = 1,
	/// <summary>An item in a list (represented by an <see cref="T:Microsoft.SharePoint.SPListItem" /> object).</summary>
	ListItem = 3,
	/// <summary>A list (represented by an <see cref="T:Microsoft.SharePoint.SPList" /> object).</summary>
	List = 4,
	/// <summary>A folder (represented by an <see cref="T:Microsoft.SharePoint.SPFolder" /> object).</summary>
	Folder = 5,
	/// <summary>A SharePoint site (represented by an <see cref="T:Microsoft.SharePoint.SPWeb" /> object).</summary>
	Web = 6,
	/// <summary>A collection of SharePoint sites (represented by an <see cref="T:Microsoft.SharePoint.SPSite" /> object).</summary>
	Site = 7
}
