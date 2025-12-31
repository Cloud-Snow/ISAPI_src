using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the Recycle Bin stage of the item.</summary>
[ClientCallableType(Name = "RecycleBinItemState")]
[SubsetCallableType]
public enum SPRecycleBinItemState
{
	[ClientCallable(Name = "None")]
	InvalidStage,
	/// <summary>Specifies that the item is in the end-user Recycle Bin.</summary>
	FirstStageRecycleBin,
	/// <summary>Specifies that the item is in the second stage of the site-collection Recycle Bin.</summary>
	SecondStageRecycleBin
}
