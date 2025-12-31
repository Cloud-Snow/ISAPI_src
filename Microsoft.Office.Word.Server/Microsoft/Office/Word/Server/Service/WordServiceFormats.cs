using System;
using System.Text;
using Microsoft.Office.Word.Server.Conversions;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Word.Server.Service;

/// <summary>Represents the enabled/disabled state for each file format supported by the service.</summary>
public class WordServiceFormats : SPAutoSerializingObject
{
	[Persisted]
	private bool m_openXmlDocDisabled;

	[Persisted]
	private bool m_word97DocDisabled;

	[Persisted]
	private bool m_rtfDisabled;

	[Persisted]
	private bool m_htmlDisabled;

	[Persisted]
	private bool m_xml2003Disabled;

	/// <summary>Gets or sets a value that indicates if the service application can read Open XML files (.docx, .docm, .dotx, .dotm, .xml).</summary>
	/// <remarks>The default value for this setting is <c>true</c>.</remarks>
	public bool OpenXmlDocument
	{
		get
		{
			return !m_openXmlDocDisabled;
		}
		set
		{
			m_openXmlDocDisabled = !value;
		}
	}

	/// <summary>Gets or sets a value that indicates if the service application can read Word 97-2003 files (.doc, .dot).</summary>
	/// <remarks>The default value for this setting is <c>true</c>.</remarks>
	public bool Word972003Document
	{
		get
		{
			return !m_word97DocDisabled;
		}
		set
		{
			m_word97DocDisabled = !value;
		}
	}

	/// <summary>Gets or sets a value that indicates if the service application can read Rich Text Format files (.rtf).</summary>
	/// <remarks>The default value for this setting is <c>true</c>.</remarks>
	public bool RichTextFormat
	{
		get
		{
			return !m_rtfDisabled;
		}
		set
		{
			m_rtfDisabled = !value;
		}
	}

	/// <summary>Gets or sets a value that indicates if the service application can read Web Page files (.htm, .mht).</summary>
	/// <remarks>The default value for this setting is <c>true</c>.</remarks>
	public bool WebPage
	{
		get
		{
			return !m_htmlDisabled;
		}
		set
		{
			m_htmlDisabled = !value;
		}
	}

	/// <summary>Gets or sets a value that indicates if the service application can read Word 2003 XML files (.xml).</summary>
	/// <remarks>The default value for this setting is <c>true</c>.</remarks>
	public bool Word2003Xml
	{
		get
		{
			return !m_xml2003Disabled;
		}
		set
		{
			m_xml2003Disabled = !value;
		}
	}

	/// <summary>Disable all file formats.</summary>
	public void DisableAll()
	{
		m_htmlDisabled = true;
		m_openXmlDocDisabled = true;
		m_rtfDisabled = true;
		m_word97DocDisabled = true;
		m_xml2003Disabled = true;
	}

	/// <summary>Disable a specific list of file formats, based on file extensions.</summary>
	/// <param name="disabledExtensions">A string representing the list of file extensions to disable. Possible values: docx, doc, mht, rtf, xml.</param>
	public void DisableFromExtensions(string[] disabledExtensions)
	{
		foreach (string extension in disabledExtensions)
		{
			SaveFormat saveFormatFromExtension = GetSaveFormatFromExtension(extension);
			SetDisabled(saveFormatFromExtension, disabled: true);
		}
	}

	/// <summary>Enable a specific list of file formats, based on file extensions.</summary>
	/// <param name="enabledExtensions">A string representing the list of file extensions to enable. Possible values: docx, doc, mht, rtf, xml.</param>
	public void EnableFromExtensions(string[] enabledExtensions)
	{
		foreach (string extension in enabledExtensions)
		{
			SaveFormat saveFormatFromExtension = GetSaveFormatFromExtension(extension);
			SetDisabled(saveFormatFromExtension, disabled: false);
		}
	}

	/// <summary>For internal use only.</summary>
	public WordServiceFormats()
	{
	}

	internal string ToExtensions()
	{
		StringBuilder stringBuilder = new StringBuilder();
		if (OpenXmlDocument)
		{
			stringBuilder.Append("docx,");
			stringBuilder.Append("dotx,");
			stringBuilder.Append("docm,");
			stringBuilder.Append("dotm,");
		}
		if (Word972003Document)
		{
			stringBuilder.Append("doc,");
			stringBuilder.Append("dot,");
		}
		if (RichTextFormat)
		{
			stringBuilder.Append("rtf,");
		}
		if (WebPage)
		{
			stringBuilder.Append("mht,");
		}
		if (Word2003Xml)
		{
			stringBuilder.Append("xml,");
		}
		if (stringBuilder.Length == 0)
		{
			return string.Empty;
		}
		stringBuilder.Remove(stringBuilder.Length - 1, 1);
		return stringBuilder.ToString();
	}

	internal static SaveFormat GetSaveFormatFromExtension(string extension)
	{
		if (string.IsNullOrEmpty(extension))
		{
			return SaveFormat.Automatic;
		}
		if (extension.StartsWith(".", StringComparison.OrdinalIgnoreCase))
		{
			extension = extension.Substring(1);
		}
		if (extension.Equals("docx", StringComparison.OrdinalIgnoreCase))
		{
			return SaveFormat.Document;
		}
		if (extension.Equals("doc", StringComparison.OrdinalIgnoreCase))
		{
			return SaveFormat.Document97;
		}
		if (extension.Equals("docm", StringComparison.OrdinalIgnoreCase))
		{
			return SaveFormat.DocumentMacroEnabled;
		}
		if (extension.Equals("pdf", StringComparison.OrdinalIgnoreCase))
		{
			return SaveFormat.PDF;
		}
		if (extension.Equals("xps", StringComparison.OrdinalIgnoreCase))
		{
			return SaveFormat.XPS;
		}
		if (extension.Equals("dotx", StringComparison.OrdinalIgnoreCase))
		{
			return SaveFormat.Template;
		}
		if (extension.Equals("dot", StringComparison.OrdinalIgnoreCase))
		{
			return SaveFormat.Template97;
		}
		if (extension.Equals("dotm", StringComparison.OrdinalIgnoreCase))
		{
			return SaveFormat.TemplateMacroEnabled;
		}
		if (extension.Equals("xml", StringComparison.OrdinalIgnoreCase))
		{
			return SaveFormat.XML;
		}
		if (extension.Equals("rtf", StringComparison.OrdinalIgnoreCase))
		{
			return SaveFormat.RTF;
		}
		if (extension.Equals("mht", StringComparison.OrdinalIgnoreCase) || extension.Equals("mhtml", StringComparison.OrdinalIgnoreCase))
		{
			return SaveFormat.MHTML;
		}
		return SaveFormat.Automatic;
	}

	internal static string GetDefaultExtension(SaveFormat format)
	{
		return format switch
		{
			SaveFormat.Automatic => null, 
			SaveFormat.Document => "docx", 
			SaveFormat.Document97 => "doc", 
			SaveFormat.DocumentMacroEnabled => "docm", 
			SaveFormat.PDF => "pdf", 
			SaveFormat.XPS => "xps", 
			SaveFormat.Template => "dotx", 
			SaveFormat.Template97 => "dot", 
			SaveFormat.TemplateMacroEnabled => "dotm", 
			SaveFormat.XML => "xml", 
			SaveFormat.RTF => "rtf", 
			SaveFormat.MHTML => "mht", 
			SaveFormat.DocumentStrict => "docx", 
			_ => throw new ArgumentOutOfRangeException("format"), 
		};
	}

	internal static bool IsExtensionWriteOnly(SaveFormat format)
	{
		if (format != SaveFormat.PDF)
		{
			return format == SaveFormat.XPS;
		}
		return true;
	}

	internal static bool IsExtensionReadable(string extension)
	{
		SaveFormat saveFormatFromExtension = GetSaveFormatFromExtension(extension);
		if (saveFormatFromExtension != SaveFormat.Automatic)
		{
			return !IsExtensionWriteOnly(saveFormatFromExtension);
		}
		return false;
	}

	private void SetDisabled(SaveFormat format, bool disabled)
	{
		switch (format)
		{
		case SaveFormat.MHTML:
			m_htmlDisabled = disabled;
			break;
		case SaveFormat.Document:
			m_openXmlDocDisabled = disabled;
			break;
		case SaveFormat.RTF:
			m_rtfDisabled = disabled;
			break;
		case SaveFormat.Document97:
			m_word97DocDisabled = disabled;
			break;
		case SaveFormat.XML:
			m_xml2003Disabled = disabled;
			break;
		}
	}
}
