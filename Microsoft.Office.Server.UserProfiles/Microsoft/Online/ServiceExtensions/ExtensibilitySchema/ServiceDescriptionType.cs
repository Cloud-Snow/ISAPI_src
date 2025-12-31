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
public class ServiceDescriptionType : OfferDependentItem
{
	private string displayNameField;

	private string provisioningTextField;

	private string provisioningErrorTextField;

	public string DisplayName
	{
		get
		{
			return displayNameField;
		}
		set
		{
			displayNameField = value;
		}
	}

	public string ProvisioningText
	{
		get
		{
			return provisioningTextField;
		}
		set
		{
			provisioningTextField = value;
		}
	}

	public string ProvisioningErrorText
	{
		get
		{
			return provisioningErrorTextField;
		}
		set
		{
			provisioningErrorTextField = value;
		}
	}
}
