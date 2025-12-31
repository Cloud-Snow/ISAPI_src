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
public class YAxisType
{
	private string titleField;

	private bool disableLabelsField;

	private bool disableLabelsFieldSpecified;

	private SeriesType[] seriesField;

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

	[XmlElement("Series")]
	public SeriesType[] Series
	{
		get
		{
			return seriesField;
		}
		set
		{
			seriesField = value;
		}
	}
}
