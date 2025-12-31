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
public class ValidationType
{
	private string regularExpressionField;

	private string minValueField;

	private string maxValueField;

	private string maxLengthField;

	private LocalizedTextId errorTitleField;

	private LocalizedTextId errorTextField;

	private LinkItemType helpLinkField;

	public string RegularExpression
	{
		get
		{
			return regularExpressionField;
		}
		set
		{
			regularExpressionField = value;
		}
	}

	[XmlElement(DataType = "integer")]
	public string MinValue
	{
		get
		{
			return minValueField;
		}
		set
		{
			minValueField = value;
		}
	}

	[XmlElement(DataType = "integer")]
	public string MaxValue
	{
		get
		{
			return maxValueField;
		}
		set
		{
			maxValueField = value;
		}
	}

	[XmlElement(DataType = "integer")]
	public string MaxLength
	{
		get
		{
			return maxLengthField;
		}
		set
		{
			maxLengthField = value;
		}
	}

	public LocalizedTextId ErrorTitle
	{
		get
		{
			return errorTitleField;
		}
		set
		{
			errorTitleField = value;
		}
	}

	public LocalizedTextId ErrorText
	{
		get
		{
			return errorTextField;
		}
		set
		{
			errorTextField = value;
		}
	}

	public LinkItemType HelpLink
	{
		get
		{
			return helpLinkField;
		}
		set
		{
			helpLinkField = value;
		}
	}
}
