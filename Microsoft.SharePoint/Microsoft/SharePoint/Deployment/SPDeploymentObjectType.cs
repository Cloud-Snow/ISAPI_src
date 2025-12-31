namespace Microsoft.SharePoint.Deployment;

/// <summary>Enumerates the valid data types for SharePoint deployment objects.</summary>
public enum SPDeploymentObjectType
{
	/// <summary>
	///   <see cref="T:Microsoft.SharePoint.SPSite" /> object.</summary>
	Site = 0,
	/// <summary>
	///   <see cref="T:Microsoft.SharePoint.SPWeb" /> object.</summary>
	Web = 1,
	/// <summary>
	///   <see cref="T:Microsoft.SharePoint.SPFolder" /> object.</summary>
	Folder = 2,
	/// <summary>
	///   <see cref="T:Microsoft.SharePoint.SPList" /> object.</summary>
	List = 3,
	/// <summary>
	///   <see cref="T:Microsoft.SharePoint.SPListItem" /> object.</summary>
	ListItem = 4,
	/// <summary>
	///   <see cref="T:Microsoft.SharePoint.SPFile" /> object.</summary>
	File = 5,
	Alert = 20,
	/// <summary>Indicates a data type that is not valid.</summary>
	Invalid = 99
}
