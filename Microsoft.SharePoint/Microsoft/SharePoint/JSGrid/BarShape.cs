namespace Microsoft.SharePoint.JSGrid;

/// <summary>Used to indicate display preferences associated with the shape and size of the specified Gantt bar.</summary>
public enum BarShape
{
	/// <summary>Indicates that no bar shape is displayed in the displayable bar area.</summary>
	None,
	/// <summary>Indicates that the bar shape is displayed using one-hundred percent of the displayable bar area.</summary>
	Full,
	/// <summary>Indicates that the bar shape is displayed only in the upper-fifty percent of the displayable bar area.</summary>
	TopHalf,
	/// <summary>Indicates that the bar shape is displayed in the middle-fifty percent of the displayable bar area.</summary>
	MidHalf,
	/// <summary>Indicates that the bar shape is displayed only in the lower fifty percent of the displayable bar area.</summary>
	BottomHalf,
	/// <summary>Indicates that the bar shape is displayed only as a single line at the top of the displayable bar area.</summary>
	TopLine,
	/// <summary>Indicates that the bar shape is displayed only as a single line at the halfway point of the displayable bar area.</summary>
	MidLine,
	/// <summary>Indicates that the bar shape is displayed only as a single line at the bottom of the displayable bar area.</summary>
	BottomLine
}
