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
public class DNSRecordType
{
	private RecordTypeType recordTypeField;

	private string priorityField;

	private string targetField;

	private string timeToLiveField;

	private string sharePointOriginalDomainField;

	public RecordTypeType RecordType
	{
		get
		{
			return recordTypeField;
		}
		set
		{
			recordTypeField = value;
		}
	}

	[XmlElement(DataType = "integer")]
	public string Priority
	{
		get
		{
			return priorityField;
		}
		set
		{
			priorityField = value;
		}
	}

	public string Target
	{
		get
		{
			return targetField;
		}
		set
		{
			targetField = value;
		}
	}

	[XmlElement(DataType = "integer")]
	public string TimeToLive
	{
		get
		{
			return timeToLiveField;
		}
		set
		{
			timeToLiveField = value;
		}
	}

	[XmlAttribute]
	public string SharePointOriginalDomain
	{
		get
		{
			return sharePointOriginalDomainField;
		}
		set
		{
			sharePointOriginalDomainField = value;
		}
	}
}
