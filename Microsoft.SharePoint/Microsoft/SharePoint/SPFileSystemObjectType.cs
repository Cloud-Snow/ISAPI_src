using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies a type of file system object. </summary>
[ClientCallableType(Name = "FileSystemObjectType")]
[SubsetCallableType]
public enum SPFileSystemObjectType
{
	/// <summary>Invalid. Value = -1.</summary>
	Invalid = -1,
	/// <summary>File. Value = 0.</summary>
	File,
	/// <summary>Folder. Value = 1.</summary>
	Folder,
	/// <summary>Web. Value = 2.</summary>
	Web
}
