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
public class AdminDownloadSettingsDataType
{
	private string manageDownloadLabelField;

	private string titleField;

	private string descriptionField;

	private DownloadItemDataType[] downloadItemField;

	private string capabilityField;

	public string ManageDownloadLabel
	{
		get
		{
			return manageDownloadLabelField;
		}
		set
		{
			manageDownloadLabelField = value;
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

	[XmlElement("DownloadItem")]
	public DownloadItemDataType[] DownloadItem
	{
		get
		{
			return downloadItemField;
		}
		set
		{
			downloadItemField = value;
		}
	}

	[XmlAttribute]
	public string Capability
	{
		get
		{
			return capabilityField;
		}
		set
		{
			capabilityField = value;
		}
	}
}
