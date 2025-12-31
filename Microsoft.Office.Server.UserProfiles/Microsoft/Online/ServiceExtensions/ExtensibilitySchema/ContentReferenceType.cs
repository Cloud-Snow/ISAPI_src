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
public class ContentReferenceType
{
	private bool deriveContentPathField;

	private string contentPathField;

	public bool DeriveContentPath
	{
		get
		{
			return deriveContentPathField;
		}
		set
		{
			deriveContentPathField = value;
		}
	}

	public string ContentPath
	{
		get
		{
			return contentPathField;
		}
		set
		{
			contentPathField = value;
		}
	}
}
