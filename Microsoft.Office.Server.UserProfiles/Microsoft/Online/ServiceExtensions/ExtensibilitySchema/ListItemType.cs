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
public class ListItemType
{
	private string idField;

	private string valueField;

	private LocalizedTextId displayTextField;

	private bool selectedField;

	public string Id
	{
		get
		{
			return idField;
		}
		set
		{
			idField = value;
		}
	}

	public string Value
	{
		get
		{
			return valueField;
		}
		set
		{
			valueField = value;
		}
	}

	public LocalizedTextId DisplayText
	{
		get
		{
			return displayTextField;
		}
		set
		{
			displayTextField = value;
		}
	}

	public bool Selected
	{
		get
		{
			return selectedField;
		}
		set
		{
			selectedField = value;
		}
	}
}
