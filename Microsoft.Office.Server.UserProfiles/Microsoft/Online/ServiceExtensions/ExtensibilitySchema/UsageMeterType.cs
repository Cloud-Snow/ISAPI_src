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
public class UsageMeterType
{
	private string titleField;

	private string imageField;

	private string imageAltTextField;

	private string consumedField;

	private string totalField;

	private string descriptionField;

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

	[XmlElement(DataType = "integer")]
	public string Consumed
	{
		get
		{
			return consumedField;
		}
		set
		{
			consumedField = value;
		}
	}

	[XmlElement(DataType = "integer")]
	public string Total
	{
		get
		{
			return totalField;
		}
		set
		{
			totalField = value;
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
}
