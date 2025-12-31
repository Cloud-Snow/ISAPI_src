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
public class LaunchLinksCollectionType
{
	private string webServiceEndpointField;

	private string serviceInfoPathField;

	private LaunchLinkItemType[] launchLinkField;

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

	[XmlElement("LaunchLink")]
	public LaunchLinkItemType[] LaunchLink
	{
		get
		{
			return launchLinkField;
		}
		set
		{
			launchLinkField = value;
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
