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
public class ShellIWLinksDataType
{
	private string webServiceEndpointField;

	private string serviceInfoPathField;

	private ServiceParameterSourceType serviceParameterSourceField;

	private bool serviceParameterSourceFieldSpecified;

	private string shellHeaderLinkTextField;

	private string shellHeaderLinkUrlField;

	private ShellHeaderNavSubItemType[] shellHeaderSubItemField;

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

	public string ShellHeaderLinkText
	{
		get
		{
			return shellHeaderLinkTextField;
		}
		set
		{
			shellHeaderLinkTextField = value;
		}
	}

	public string ShellHeaderLinkUrl
	{
		get
		{
			return shellHeaderLinkUrlField;
		}
		set
		{
			shellHeaderLinkUrlField = value;
		}
	}

	[XmlElement("ShellHeaderSubItem")]
	public ShellHeaderNavSubItemType[] ShellHeaderSubItem
	{
		get
		{
			return shellHeaderSubItemField;
		}
		set
		{
			shellHeaderSubItemField = value;
		}
	}
}
