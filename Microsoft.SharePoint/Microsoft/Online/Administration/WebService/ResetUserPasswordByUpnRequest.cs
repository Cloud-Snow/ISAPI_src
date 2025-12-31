using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "ResetUserPasswordByUpnRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class ResetUserPasswordByUpnRequest : Request
{
	private bool? ForceChangePasswordField;

	private string NewPasswordField;

	private string UserPrincipalNameField;

	[DataMember]
	internal bool? ForceChangePassword
	{
		get
		{
			return ForceChangePasswordField;
		}
		set
		{
			ForceChangePasswordField = value;
		}
	}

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
