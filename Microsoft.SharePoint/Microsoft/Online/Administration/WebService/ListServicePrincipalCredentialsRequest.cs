using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "ListServicePrincipalCredentialsRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class ListServicePrincipalCredentialsRequest : Request
{
	private Guid ObjectIdField;

	[DataMember]
	internal Guid ObjectId
	{
		get
		{
			return ObjectIdField;
		}
		set
		{
			ObjectIdField = value;
		}
	}
}
