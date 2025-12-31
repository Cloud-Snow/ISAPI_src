using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "GetUserByUpnRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class GetUserByUpnRequest : Request
{
	private bool? ReturnDeletedUsersField;

	private string UserPrincipalNameField;

	[DataMember]
	internal bool? ReturnDeletedUsers
	{
		get
		{
			return ReturnDeletedUsersField;
		}
		set
		{
			ReturnDeletedUsersField = value;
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
