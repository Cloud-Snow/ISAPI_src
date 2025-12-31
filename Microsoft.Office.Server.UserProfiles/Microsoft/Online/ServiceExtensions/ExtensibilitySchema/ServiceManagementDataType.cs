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
public class ServiceManagementDataType
{
	private string webServiceEndpointField;

	private string serviceInfoPathField;

	private ServiceParameterSourceType serviceParameterSourceField;

	private bool serviceParameterSourceFieldSpecified;

	private IWHomeDataItemType[] iWHomeDataItemField;

	private ServiceManagementDataItemType[] serviceManagementDataItemField;

	private CachingPolicy cachePolicyField;

	private bool cachePolicyFieldSpecified;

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

	[XmlElement("IWHomeDataItem")]
	public IWHomeDataItemType[] IWHomeDataItem
	{
		get
		{
			return iWHomeDataItemField;
		}
		set
		{
			iWHomeDataItemField = value;
		}
	}

	[XmlElement("ServiceManagementDataItem")]
	public ServiceManagementDataItemType[] ServiceManagementDataItem
	{
		get
		{
			return serviceManagementDataItemField;
		}
		set
		{
			serviceManagementDataItemField = value;
		}
	}

	[XmlAttribute]
	public CachingPolicy CachePolicy
	{
		get
		{
			return cachePolicyField;
		}
		set
		{
			cachePolicyField = value;
		}
	}

	[XmlIgnore]
	public bool CachePolicySpecified
	{
		get
		{
			return cachePolicyFieldSpecified;
		}
		set
		{
			cachePolicyFieldSpecified = value;
		}
	}
}
