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
public class XAxisType
{
	private string titleField;

	private string dataFieldField;

	private bool disableLabelsField;

	private bool disableLabelsFieldSpecified;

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

	public string DataField
	{
		get
		{
			return dataFieldField;
		}
		set
		{
			dataFieldField = value;
		}
	}

	public bool DisableLabels
	{
		get
		{
			return disableLabelsField;
		}
		set
		{
			disableLabelsField = value;
		}
	}

	[XmlIgnore]
	public bool DisableLabelsSpecified
	{
		get
		{
			return disableLabelsFieldSpecified;
		}
		set
		{
			disableLabelsFieldSpecified = value;
		}
	}
}
