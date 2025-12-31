using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "ListPartnerContractsRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class ListPartnerContractsRequest : Request
{
	private PartnerContractSearchDefinition PartnerContractSearchDefinitionField;

	[DataMember]
	internal PartnerContractSearchDefinition PartnerContractSearchDefinition
	{
		get
		{
			return PartnerContractSearchDefinitionField;
		}
		set
		{
			PartnerContractSearchDefinitionField = value;
		}
	}
}
