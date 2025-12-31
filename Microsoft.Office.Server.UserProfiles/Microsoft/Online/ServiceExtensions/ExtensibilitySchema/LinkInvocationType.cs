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
public class LinkInvocationType
{
	private LinkInvocationEnum invocationTypeField;

	private string windowWidthField;

	private string windowHeightField;

	public LinkInvocationEnum InvocationType
	{
		get
		{
			return invocationTypeField;
		}
		set
		{
			invocationTypeField = value;
		}
	}

	[XmlElement(DataType = "integer")]
	public string WindowWidth
	{
		get
		{
			return windowWidthField;
		}
		set
		{
			windowWidthField = value;
		}
	}

	[XmlElement(DataType = "integer")]
	public string WindowHeight
	{
		get
		{
			return windowHeightField;
		}
		set
		{
			windowHeightField = value;
		}
	}
}
