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
public class AddonServicesType
{
	private string serviceInfoPathField;

	private string[] addonServiceIdField;

	public string ServiceInfoPath
	{
		get
		{
			return serviceInfoPathField;
		}
		set
		{
			serviceInfoPathField = value;
		}
	}

	[XmlElement("AddonServiceId")]
	public string[] AddonServiceId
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
}
