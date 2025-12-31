using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "RemovePartnerRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class RemovePartnerRequest : Request
{
	private Guid ContractIdField;

	private Guid PartnerTenantIdField;

	[DataMember]
	internal Guid ContractId
	{
		get
		{
			return ContractIdField;
		}
		set
		{
			ContractIdField = value;
		}
	}

	[DataMember]
	internal Guid PartnerTenantId
	{
		get
		{
			return PartnerTenantIdField;
		}
		set
		{
			PartnerTenantIdField = value;
		}
	}
}
