using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "ListServicePrincipalCredentialsBySpnRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class ListServicePrincipalCredentialsBySpnRequest : Request
{
	private string ServicePrincipalNameField;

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
