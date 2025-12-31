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
public class LinkItemType
{
	private LocalizedTextId linkTextField;

	private LocalizedTextId tooltipField;

	private LinkInvocationType linkTypeField;

	private string linkUrlField;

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

	public LocalizedTextId Tooltip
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
}
