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
public class HealthItemType
{
	private string titleField;

	private string descriptionField;

	private string imageField;

	private string imageAltTextField;

	private HealthStatusType statusField;

	private HealthSubitemType[] healthSubitemField;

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

	public string Image
	{
		get
		{
			return imageField;
		}
		set
		{
			imageField = value;
		}
	}

	public string ImageAltText
	{
		get
		{
			return imageAltTextField;
		}
		set
		{
			imageAltTextField = value;
		}
	}

	public HealthStatusType Status
	{
		get
		{
			return statusField;
		}
		set
		{
			statusField = value;
		}
	}

	[XmlElement("HealthSubitem")]
	public HealthSubitemType[] HealthSubitem
	{
		get
		{
			return healthSubitemField;
		}
		set
		{
			healthSubitemField = value;
		}
	}
}
