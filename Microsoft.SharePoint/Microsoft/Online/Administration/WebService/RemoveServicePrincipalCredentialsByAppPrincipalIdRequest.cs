using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "RemoveServicePrincipalCredentialsByAppPrincipalIdRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class RemoveServicePrincipalCredentialsByAppPrincipalIdRequest : Request
{
	private Guid AppPrincipalIdField;

	private Guid[] KeyIdsField;

	[DataMember]
	internal Guid AppPrincipalId
	{
		get
		{
			return AppPrincipalIdField;
		}
		set
		{
			AppPrincipalIdField = value;
		}
	}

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
}
