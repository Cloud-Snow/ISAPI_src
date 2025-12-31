using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the recursive scope of a view for a document library.</summary>
[ClientCallableType(Name = "ViewScope", ServerTypeId = "{ABA82FB7-B9B3-4b03-9D2A-0D82F3199037}")]
[SubsetCallableType]
public enum SPViewScope
{
	/// <summary>Show only the files and subfolders of a specific folder.</summary>
	[ClientCallable(Name = "DefaultValue")]
	Default,
	/// <summary>Show all files of all folders.</summary>
	Recursive,
	/// <summary>Show all files and all subfolders of all folders.</summary>
	RecursiveAll,
	/// <summary>Show only the files of a specific folder.</summary>
	FilesOnly
}
