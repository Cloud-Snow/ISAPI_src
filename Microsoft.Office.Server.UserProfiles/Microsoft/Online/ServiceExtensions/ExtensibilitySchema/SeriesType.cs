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
public class SeriesType
{
	private string legendTextField;

	private string dataFieldField;

	private SeriesChartType chartTypeField;

	private bool chartTypeFieldSpecified;

	private string colorField;

	public string LegendText
	{
		get
		{
			return legendTextField;
		}
		set
		{
			legendTextField = value;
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

	public SeriesChartType ChartType
	{
		get
		{
			return chartTypeField;
		}
		set
		{
			chartTypeField = value;
		}
	}

	[XmlIgnore]
	public bool ChartTypeSpecified
	{
		get
		{
			return chartTypeFieldSpecified;
		}
		set
		{
			chartTypeFieldSpecified = value;
		}
	}

	public string Color
	{
		get
		{
			return colorField;
		}
		set
		{
			colorField = value;
		}
	}
}
