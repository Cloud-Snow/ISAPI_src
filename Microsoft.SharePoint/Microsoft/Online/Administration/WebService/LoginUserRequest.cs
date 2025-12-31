using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "LoginUserRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class LoginUserRequest : Request
{
	private Guid? AccountIdField;

	private DomainSearchFilter SearchFilterField;

	private string UserPrincipalNameField;

	[DataMember]
	internal Guid? AccountId
	{
		get
		{
			return AccountIdField;
		}
		set
		{
			AccountIdField = value;
		}
	}

	[DataMember]
	internal DomainSearchFilter SearchFilter
	{
		get
		{
			return SearchFilterField;
		}
		set
		{
			SearchFilterField = value;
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
