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
public class ServiceSettingDataType
{
	private LocalizedTextId titleField;

	private TaskCollectionDataType[] taskGroupField;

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

	[XmlElement("TaskGroup")]
	public TaskCollectionDataType[] TaskGroup
	{
		get
		{
			return taskGroupField;
		}
		set
		{
			taskGroupField = value;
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
