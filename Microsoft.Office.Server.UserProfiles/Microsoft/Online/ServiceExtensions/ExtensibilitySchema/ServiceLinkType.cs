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
public class ServiceLinkType
{
	private string titleField;

	private string subtitleField;

	private string linkUrlField;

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

	public string Subtitle
	{
		get
		{
			return subtitleField;
		}
		set
		{
			subtitleField = value;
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
