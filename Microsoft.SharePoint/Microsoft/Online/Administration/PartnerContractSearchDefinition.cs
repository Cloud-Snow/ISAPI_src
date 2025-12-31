using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "PartnerContractSearchDefinition", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class PartnerContractSearchDefinition : SearchDefinition
{
	private string DomainNameField;

	private Guid? ManagedTenantIdField;

	[DataMember]
	internal string DomainName
	{
		get
		{
			return DomainNameField;
		}
		set
		{
			DomainNameField = value;
		}
	}

	[DataMember]
	internal Guid? ManagedTenantId
	{
		get
		{
			return ManagedTenantIdField;
		}
		set
		{
			ManagedTenantIdField = value;
		}
	}
}
