using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "DomainDnsNullRecord", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class DomainDnsNullRecord : DomainDnsRecord
{
	private DomainDnsRecordError ErrorField;

	[DataMember]
	internal DomainDnsRecordError Error
	{
		get
		{
			return ErrorField;
		}
		set
		{
			ErrorField = value;
		}
	}
}
