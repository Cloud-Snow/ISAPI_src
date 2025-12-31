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
public class ObjectLinkType : OfferDependentItem
{
	private LinkInvocationType linkTypeField;

	private string titleField;

	private string linkTextField;

	private string linkUrlField;

	private string trackingIdField;

	private string tooltipField;

	private string errorTooltipField;

	public LinkInvocationType LinkType
	{
		get
		{
			return linkTypeField;
		}
		set
		{
			linkTypeField = value;
		}
	}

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

	public string LinkUrl
	{
		get
		{
			return linkUrlField;
		}
		set
		{
			linkUrlField = value;
		}
	}

	public string TrackingId
	{
		get
		{
			return trackingIdField;
		}
		set
		{
			trackingIdField = value;
		}
	}

	public string Tooltip
	{
		get
		{
			return tooltipField;
		}
		set
		{
			tooltipField = value;
		}
	}

	public string ErrorTooltip
	{
		get
		{
			return errorTooltipField;
		}
		set
		{
			errorTooltipField = value;
		}
	}
}
