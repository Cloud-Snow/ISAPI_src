namespace Microsoft.Office.Word.Server.Conversions;

/// <summary>Represents how the compatibility mode can be set for output files.</summary>
public enum CompatibilityMode
{
	/// <summary>Use Word 97-2003 compatibility mode.</summary>
	Word2003 = 11,
	/// <summary>Use Word 2007 compatibility mode.</summary>
	Word2007 = 12,
	/// <summary>Use Word 2010 compatibility mode.</summary>
	Word2010 = 14,
	Word2013 = 15,
	/// <summary>Use the compatibility mode specified by the input file.</summary>
	MaintainCurrentSetting = 0,
	/// <summary>Use the most newest compatibility mode supported by the service.</summary>
	Current = -1
}
