using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the type of Recycle Bin item.</summary>
[ClientCallableType(Name = "RecycleBinItemType")]
[SubsetCallableType]
public enum SPRecycleBinItemType
{
	[ClientCallable(Name = "None")]
	Invalid,
	/// <summary>Specifies a file.</summary>
	File,
	/// <summary>Specifies a file version.</summary>
	FileVersion,
	/// <summary>Specifies a list item.</summary>
	ListItem,
	/// <summary>Specifies a list.</summary>
	List,
	/// <summary>Specifies a folder.</summary>
	Folder,
	/// <summary>Specifies a folder that contains a list.</summary>
	FolderWithLists,
	/// <summary>Specifies an attachment.</summary>
	Attachment,
	ListItemVersion,
	CascadeParent,
	Web,
	App
}
