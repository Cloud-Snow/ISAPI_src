using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "RemoveServicePrincipalCredentialsBySpnRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class RemoveServicePrincipalCredentialsBySpnRequest : Request
{
	private Guid[] KeyIdsField;

	private string ServicePrincipalNameField;

	[DataMember]
	internal Guid[] KeyIds
	{
		get
		{
			return KeyIdsField;
		}
		set
		{
			KeyIdsField = value;
		}
	}

	[DataMember]
	internal string ServicePrincipalName
	{
		get
		{
			return ServicePrincipalNameField;
		}
		set
		{
			ServicePrincipalNameField = value;
		}
	}
}
