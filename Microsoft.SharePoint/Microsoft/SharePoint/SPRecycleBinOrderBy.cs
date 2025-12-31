using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the column by which to order a Recycle Bin query.</summary>
[SubsetCallableType]
public enum SPRecycleBinOrderBy
{
	/// <summary>Order by minimum size.</summary>
	Min = 0,
	/// <summary>Use default order.</summary>
	Default = 0,
	/// <summary>Name column.</summary>
	Title = 0,
	/// <summary>Original Location column.</summary>
	DirName = 1,
	/// <summary>Created By column.</summary>
	Author = 2,
	/// <summary>Deleted column.</summary>
	DeletedDate = 3,
	/// <summary>Size column.</summary>
	Size = 4,
	/// <summary>Deleted By column.</summary>
	DeletedBy = 5,
	None = 6,
	/// <summary>Order by maximum size.</summary>
	Max = 6
}
