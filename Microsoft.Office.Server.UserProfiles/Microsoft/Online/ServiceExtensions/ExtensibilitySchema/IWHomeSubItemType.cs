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
public class IWHomeSubItemType
{
	private string addonServiceIdField;

	private string linkTextField;

	private string linkURLField;

	public string AddonServiceId
	{
		get
		{
			return addonServiceIdField;
		}
		set
		{
			addonServiceIdField = value;
		}
	}

	public string LinkText
	{
		get
		{
			return linkTextField;
		}
		set
		{
			linkTextField = value;
		}
	}

	public string LinkURL
	{
		get
		{
			return linkURLField;
		}
		set
		{
			linkURLField = value;
		}
	}
}
