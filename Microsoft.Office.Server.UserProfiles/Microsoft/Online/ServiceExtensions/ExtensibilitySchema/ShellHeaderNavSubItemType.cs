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
public class ShellHeaderNavSubItemType
{
	private LocalizedTextId linkTextField;

	private string linkURLField;

	private LocalizedTextId linkToolTipField;

	private LinkInvocationType linkInvocationField;

	private string trackingIdField;

	public LocalizedTextId LinkText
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

	public LocalizedTextId LinkToolTip
	{
		get
		{
			return linkToolTipField;
		}
		set
		{
			linkToolTipField = value;
		}
	}

	public LinkInvocationType LinkInvocation
	{
		get
		{
			return linkInvocationField;
		}
		set
		{
			linkInvocationField = value;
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
}
