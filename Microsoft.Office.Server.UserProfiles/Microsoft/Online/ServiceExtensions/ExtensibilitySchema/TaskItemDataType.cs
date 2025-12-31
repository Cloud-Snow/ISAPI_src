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
public class TaskItemDataType
{
	private LinkItemType[] taskField;

	private string capabilityField;

	[XmlElement("Task")]
	public LinkItemType[] Task
	{
		get
		{
			return taskField;
		}
		set
		{
			taskField = value;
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
