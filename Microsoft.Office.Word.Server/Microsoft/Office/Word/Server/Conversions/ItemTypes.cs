using System;

namespace Microsoft.Office.Word.Server.Conversions;

/// <summary>Represents the categories of items that can be retrieved using the <see cref="M:Microsoft.Office.Word.Server.Conversions.ConversionJobStatus.GetItems(Microsoft.Office.Word.Server.Conversions.ItemTypes)" /> method.</summary>
[Flags]
public enum ItemTypes
{
	/// <summary>Represents items that have completed successfully.</summary>
	Succeeded = 1,
	/// <summary>Represents items that are currently being processed.</summary>
	InProgress = 2,
	/// <summary>Represents items that have not yet been processed.</summary>
	NotStarted = 4,
	/// <summary>Represents items that have failed.</summary>
	Failed = 8,
	/// <summary>Represents items that have been canceled.</summary>
	Canceled = 0x10
}
