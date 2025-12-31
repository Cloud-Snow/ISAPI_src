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
public class EntryFieldType
{
	private LocalizedTextId fieldNameField;

	private string fieldIDField;

	private FieldType fieldTypeField;

	private ListItemType[] listItemField;

	private LinkItemType hyperlinkField;

	private string exampleTextField;

	private ValidationType validationField;

	public LocalizedTextId FieldName
	{
		get
		{
			return fieldNameField;
		}
		set
		{
			fieldNameField = value;
		}
	}

	public string FieldID
	{
		get
		{
			return fieldIDField;
		}
		set
		{
			fieldIDField = value;
		}
	}

	public FieldType FieldType
	{
		get
		{
			return fieldTypeField;
		}
		set
		{
			fieldTypeField = value;
		}
	}

	[XmlElement("ListItem")]
	public ListItemType[] ListItem
	{
		get
		{
			return listItemField;
		}
		set
		{
			listItemField = value;
		}
	}

	public LinkItemType Hyperlink
	{
		get
		{
			return hyperlinkField;
		}
		set
		{
			hyperlinkField = value;
		}
	}

	public string ExampleText
	{
		get
		{
			return exampleTextField;
		}
		set
		{
			exampleTextField = value;
		}
	}

	public ValidationType Validation
	{
		get
		{
			return validationField;
		}
		set
		{
			validationField = value;
		}
	}
}
