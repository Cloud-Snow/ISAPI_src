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
public class FieldSetType
{
	private LocalizedTextId titleField;

	private LocalizedTextId descriptionField;

	private EntryFieldType[] entryFieldField;

	public LocalizedTextId Title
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

	public LocalizedTextId Description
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

	[XmlElement("EntryField")]
	public EntryFieldType[] EntryField
	{
		get
		{
			return entryFieldField;
		}
		set
		{
			entryFieldField = value;
		}
	}
}
