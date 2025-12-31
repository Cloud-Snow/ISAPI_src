namespace Microsoft.Office.Word.Server.Conversions;

/// <summary>Represents the supported save formats for output files.</summary>
public enum SaveFormat
{
	/// <summary>Use the file extension of the output file to determine output format.</summary>
	Automatic,
	/// <summary>Save output file as a Word Document (.docx).</summary>
	Document,
	/// <summary>Save output file as a Word Macro-Enabled Document (.docm).</summary>
	DocumentMacroEnabled,
	/// <summary>Save output file as a Word 97-2003 Document (.doc).</summary>
	Document97,
	/// <summary>Save output file as a Word Template (.dotx).</summary>
	Template,
	/// <summary>Save output file as a Word Macro-Enabled Template (.dotm).</summary>
	TemplateMacroEnabled,
	/// <summary>Save output file as a Word 97-2003 Template (.dot).</summary>
	Template97,
	/// <summary>Save output file as a Single File Web Page (.mht).</summary>
	MHTML,
	/// <summary>Save output file as a PDF (.pdf).</summary>
	PDF,
	/// <summary>Save output file as a Rich Text Format document (.rtf).</summary>
	RTF,
	/// <summary>Save output file as a Word XML Document (.xml).</summary>
	XML,
	/// <summary>Save output file as a XPS Document (.xps).</summary>
	XPS,
	DocumentStrict
}
