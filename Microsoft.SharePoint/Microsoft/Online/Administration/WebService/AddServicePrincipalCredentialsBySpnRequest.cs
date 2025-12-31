using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "AddServicePrincipalCredentialsBySpnRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class AddServicePrincipalCredentialsBySpnRequest : Request
{
	private ServicePrincipalCredential[] CredentialsField;

	private string ServicePrincipalNameField;

	[DataMember]
	internal ServicePrincipalCredential[] Credentials
	{
		get
		{
			return CredentialsField;
		}
		set
		{
			CredentialsField = value;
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
