using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "DomainDnsSrvRecord", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class DomainDnsSrvRecord : DomainDnsRecord
{
	private string NameTargetField;

	private int? PortField;

	private int? PriorityField;

	private string ProtocolField;

	private string ServiceField;

	private int? WeightField;

	[DataMember]
	internal string NameTarget
	{
		get
		{
			return NameTargetField;
		}
		set
		{
			NameTargetField = value;
		}
	}

	[DataMember]
	internal int? Port
	{
		get
		{
			return PortField;
		}
		set
		{
			PortField = value;
		}
	}

	[DataMember]
	internal int? Priority
	{
		get
		{
			return PriorityField;
		}
		set
		{
			PriorityField = value;
		}
	}

	[DataMember]
	internal string Protocol
	{
		get
		{
			return ProtocolField;
		}
		set
		{
			ProtocolField = value;
		}
	}

	[DataMember]
	internal string Service
	{
		get
		{
			return ServiceField;
		}
		set
		{
			ServiceField = value;
		}
	}

	[DataMember]
	internal int? Weight
	{
		get
		{
			return WeightField;
		}
		set
		{
			WeightField = value;
		}
	}
}
