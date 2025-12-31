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
public class ManagementSubitemType
{
	private string addonServiceIdField;

	private string linkTextField;

	private string linkTooltipField;

	private string linkUrlField;

	private string essentialsOfferField;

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

	public string LinkTooltip
	{
		get
		{
			return linkTooltipField;
		}
		set
		{
			linkTooltipField = value;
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

	public string EssentialsOffer
	{
		get
		{
			return essentialsOfferField;
		}
		set
		{
			essentialsOfferField = value;
		}
	}
}
