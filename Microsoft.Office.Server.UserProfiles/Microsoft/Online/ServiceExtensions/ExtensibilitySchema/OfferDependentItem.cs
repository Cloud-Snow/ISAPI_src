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
[XmlInclude(typeof(IWHomeDataItemType))]
[XmlInclude(typeof(ObjectLinkType))]
[XmlInclude(typeof(ServiceDescriptionType))]
[XmlInclude(typeof(ServiceManagementDataItemType))]
[XmlType(Namespace = "http://schemas.microsoft.com/online/serviceextensions/2009/08/ExtensibilitySchema.xsd")]
public abstract class OfferDependentItem
{
	private string essentialsOfferField;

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
