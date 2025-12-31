using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the format to use in displaying date and time fields.</summary>
[ClientCallableType(Name = "DateTimeFieldFormatType")]
[SubsetCallableType]
public enum SPDateTimeFieldFormatType
{
	/// <summary>Only the date is displayed.</summary>
	DateOnly,
	/// <summary>Both the date and the time are displayed.</summary>
	DateTime
}
