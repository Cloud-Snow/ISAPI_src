using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "ConvertFederatedUserToManagedRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class ConvertFederatedUserToManagedRequest : Request
{
	private string NewPasswordField;

	private string UserPrincipalNameField;

	[DataMember]
	internal string NewPassword
	{
		get
		{
			return NewPasswordField;
		}
		set
		{
			NewPasswordField = value;
		}
	}

	[DataMember]
	internal string UserPrincipalName
	{
		get
		{
			return UserPrincipalNameField;
		}
		set
		{
			UserPrincipalNameField = value;
		}
	}
}
