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
public class ReportType
{
	private string titleField;

	private string descriptionField;

	private string endpointField;

	private string aPIField;

	private int numberOfEntriesField;

	private SeriesChartType chartTypeField;

	private XAxisType xAxisField;

	private YAxisType yAxisField;

	private ActionLinkItemType[] actionLinksField;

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

	public string Description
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

	public string Endpoint
	{
		get
		{
			return endpointField;
		}
		set
		{
			endpointField = value;
		}
	}

	public string API
	{
		get
		{
			return aPIField;
		}
		set
		{
			aPIField = value;
		}
	}

	public int NumberOfEntries
	{
		get
		{
			return numberOfEntriesField;
		}
		set
		{
			numberOfEntriesField = value;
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

	public XAxisType XAxis
	{
		get
		{
			return xAxisField;
		}
		set
		{
			xAxisField = value;
		}
	}

	public YAxisType YAxis
	{
		get
		{
			return yAxisField;
		}
		set
		{
			yAxisField = value;
		}
	}

	[XmlArrayItem("ActionLinkItem", IsNullable = false)]
	public ActionLinkItemType[] ActionLinks
	{
		get
		{
			return actionLinksField;
		}
		set
		{
			actionLinksField = value;
		}
	}
}
