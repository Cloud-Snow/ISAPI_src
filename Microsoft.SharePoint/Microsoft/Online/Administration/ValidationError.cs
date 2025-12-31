using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;
using System.Xml;

namespace Microsoft.Online.Administration;

[DataContract(Name = "ValidationError", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class ValidationError : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private XmlElement ErrorDetailField;

	private bool ResolvedField;

	private string ServiceInstanceField;

	private DateTime TimestampField;

	public ExtensionDataObject ExtensionData
	{
		get
		{
			return extensionDataField;
		}
		set
		{
			extensionDataField = value;
		}
	}

	[DataMember]
	internal XmlElement ErrorDetail
	{
		get
		{
			return ErrorDetailField;
		}
		set
		{
			ErrorDetailField = value;
		}
	}

	[DataMember]
	internal bool Resolved
	{
		get
		{
			return ResolvedField;
		}
		set
		{
			ResolvedField = value;
		}
	}

	[DataMember]
	internal string ServiceInstance
	{
		get
		{
			return ServiceInstanceField;
		}
		set
		{
			ServiceInstanceField = value;
		}
	}

	[DataMember]
	internal DateTime Timestamp
	{
		get
		{
			return TimestampField;
		}
		set
		{
			TimestampField = value;
		}
	}
}
