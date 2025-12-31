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
public class ServiceSettingCollectionDataType
{
	private string webServiceEndpointField;

	private string serviceInfoPathField;

	private ServiceParameterSourceType serviceParameterSourceField;

	private bool serviceParameterSourceFieldSpecified;

	private string serviceSettingProvisioningTextField;

	private string serviceSettingProvisioningErrorTextField;

	private ServiceSettingDataType[] serviceSettingField;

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

	public string ServiceSettingProvisioningText
	{
		get
		{
			return serviceSettingProvisioningTextField;
		}
		set
		{
			serviceSettingProvisioningTextField = value;
		}
	}

	public string ServiceSettingProvisioningErrorText
	{
		get
		{
			return serviceSettingProvisioningErrorTextField;
		}
		set
		{
			serviceSettingProvisioningErrorTextField = value;
		}
	}

	[XmlElement("ServiceSetting")]
	public ServiceSettingDataType[] ServiceSetting
	{
		get
		{
			return serviceSettingField;
		}
		set
		{
			serviceSettingField = value;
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
