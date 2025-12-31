using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "AddPartnerRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class AddPartnerRequest : Request
{
	private AuthorizedService[] AuthorizedServicesField;

	private Guid PartnerTenantIdField;

	[DataMember]
	internal AuthorizedService[] AuthorizedServices
	{
		get
		{
			return AuthorizedServicesField;
		}
		set
		{
			AuthorizedServicesField = value;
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
