namespace Microsoft.SharePoint.JSGrid;

/// <summary>Indicates the patterns used to display Gantt bars within the grid control.</summary>
public enum BarPattern
{
	/// <summary>Indicates that the pattern used within Gantt bars contains no colors and no shading.</summary>
	Empty,
	/// <summary>Indicates whether the pattern used within Gantt bars is displayed with a solid color.</summary>
	Solid,
	/// <summary>Indicates that the pattern used within Gantt bars contains twenty-five percent dotted shading.</summary>
	Dots25Pct,
	/// <summary>Indicates that the pattern used within Gantt bars contains fifty percent dotted shading.</summary>
	Dots50Pct,
	/// <summary>Indicates that the pattern used within Gantt bars contains seventy-five percent dotted shading.</summary>
	Dots75Pct,
	/// <summary>Indicates whether the line pattern used within Gantt bars is drawn in an upper-left to lower-right display pattern.</summary>
	NW2SEDiag,
	/// <summary>Indicates whether the line pattern used within Gantt bars is drawn in a lower-left to upper-right display pattern.</summary>
	SW2NEDiag,
	/// <summary>Indicates that the pattern used within Gantt bars contains a crossed hatch pattern.</summary>
	BothDiag,
	/// <summary>Specifies whether the pattern used within Gantt bars is displayed with only the vertical component of grid lines.</summary>
	VertLines,
	/// <summary>Specifies whether the pattern used within Gantt bars is displayed with only the horizontal component of grid lines.</summary>
	HorizLines,
	/// <summary>Specifies whether the pattern used within Gantt bars is displayed with gridlines.</summary>
	GridLines
}
