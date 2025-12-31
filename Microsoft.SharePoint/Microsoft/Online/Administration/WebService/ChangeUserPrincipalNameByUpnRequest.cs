using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "ChangeUserPrincipalNameByUpnRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class ChangeUserPrincipalNameByUpnRequest : Request
{
	private string ImmutableIdField;

	private string NewPasswordField;

	private string NewUserPrincipalNameField;

	private string UserPrincipalNameField;

	[DataMember]
	internal string ImmutableId
	{
		get
		{
			return ImmutableIdField;
		}
		set
		{
			ImmutableIdField = value;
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
	internal string NewUserPrincipalName
	{
		get
		{
			return NewUserPrincipalNameField;
		}
		set
		{
			NewUserPrincipalNameField = value;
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
