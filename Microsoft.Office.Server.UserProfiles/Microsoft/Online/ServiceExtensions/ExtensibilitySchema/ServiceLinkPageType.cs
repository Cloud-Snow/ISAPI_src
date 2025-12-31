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
public class ServiceLinkPageType
{
	private string titleField;

	private string linkTextField;

	private string linkUrlField;

	private string imageField;

	private string imageAltTextField;

	private ServiceLinkType[] serviceLinkItemField;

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

	public string Image
	{
		get
		{
			return imageField;
		}
		set
		{
			imageField = value;
		}
	}

	public string ImageAltText
	{
		get
		{
			return imageAltTextField;
		}
		set
		{
			imageAltTextField = value;
		}
	}

	[XmlElement("ServiceLinkItem")]
	public ServiceLinkType[] ServiceLinkItem
	{
		get
		{
			return serviceLinkItemField;
		}
		set
		{
			serviceLinkItemField = value;
		}
	}
}
