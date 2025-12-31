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
public class TaskCollectionDataType
{
	private LocalizedTextId titleField;

	private LocalizedTextId descriptionField;

	private TaskItemDataType[] taskItemField;

	private string capabilityField;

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

	[XmlElement("TaskItem")]
	public TaskItemDataType[] TaskItem
	{
		get
		{
			return taskItemField;
		}
		set
		{
			taskItemField = value;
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
