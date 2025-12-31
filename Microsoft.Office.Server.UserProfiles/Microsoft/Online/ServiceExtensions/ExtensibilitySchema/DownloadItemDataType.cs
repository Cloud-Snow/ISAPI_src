using System;
using System.CodeDom.Compiler;
using System.ComponentModel;
using System.Diagnostics;
using System.Xml.Serialization;

namespace Microsoft.Online.ServiceExtensions.ExtensibilitySchema;

[DebuggerStepThrough]
[DesignerCategory("code")]
[GeneratedCode("xsd", "4.0.30319.1")]
[Serializable]
[XmlType(Namespace = "http://schemas.microsoft.com/online/serviceextensions/2009/08/ExtensibilitySchema.xsd")]
public class DownloadItemDataType
{
	private DownloadType typeField;

	private string titleField;

	private string descriptionField;

	private string supportedLanguagesField;

	private string helpLinkTextField;

	private string helpLinkUrlField;

	public DownloadType Type
	{
		get
		{
			return typeField;
		}
		set
		{
			typeField = value;
		}
	}

	public string Title
	{
		get
		{
			return titleField;
		}
		set
		{
			titleField = value;
		}
	}

	public string Description
	{
		get
		{
			return descriptionField;
		}
		set
		{
			descriptionField = value;
		}
	}

	public string SupportedLanguages
	{
		get
		{
			return supportedLanguagesField;
		}
		set
		{
			supportedLanguagesField = value;
		}
	}

	public string HelpLinkText
	{
		get
		{
			return helpLinkTextField;
		}
		set
		{
			helpLinkTextField = value;
		}
	}

	public string HelpLinkUrl
	{
		get
		{
			return helpLinkUrlField;
		}
		set
		{
			helpLinkUrlField = value;
		}
	}
}
