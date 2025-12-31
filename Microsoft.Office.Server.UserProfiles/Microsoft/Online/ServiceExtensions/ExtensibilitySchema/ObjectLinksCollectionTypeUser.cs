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
[XmlType(AnonymousType = true, Namespace = "http://schemas.microsoft.com/online/serviceextensions/2009/08/ExtensibilitySchema.xsd")]
public class ObjectLinksCollectionTypeUser
{
	private string webServiceEndpointField;

	private string serviceInfoPathField;

	private ServiceParameterSourceType serviceParameterSourceField;

	private bool serviceParameterSourceFieldSpecified;

	private ObjectLinkType[] objectLinkField;

	public string WebServiceEndpoint
	{
		get
		{
			return webServiceEndpointField;
		}
		set
		{
			webServiceEndpointField = value;
		}
	}

	public string ServiceInfoPath
	{
		get
		{
			return serviceInfoPathField;
		}
		set
		{
			serviceInfoPathField = value;
		}
	}

	public ServiceParameterSourceType ServiceParameterSource
	{
		get
		{
			return serviceParameterSourceField;
		}
		set
		{
			serviceParameterSourceField = value;
		}
	}

	[XmlIgnore]
	public bool ServiceParameterSourceSpecified
	{
		get
		{
			return serviceParameterSourceFieldSpecified;
		}
		set
		{
			serviceParameterSourceFieldSpecified = value;
		}
	}

	[XmlElement("ObjectLink")]
	public ObjectLinkType[] ObjectLink
	{
		get
		{
			return objectLinkField;
		}
		set
		{
			objectLinkField = value;
		}
	}
}
