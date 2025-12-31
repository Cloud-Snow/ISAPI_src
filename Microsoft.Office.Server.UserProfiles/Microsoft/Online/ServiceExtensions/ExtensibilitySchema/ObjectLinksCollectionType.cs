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
public class ObjectLinksCollectionType
{
	private ObjectLinksCollectionTypeUser userField;

	private CachingPolicy cachePolicyField;

	private bool cachePolicyFieldSpecified;

	public ObjectLinksCollectionTypeUser User
	{
		get
		{
			return userField;
		}
		set
		{
			userField = value;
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
