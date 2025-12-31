using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "RestoreUserByUpnRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class RestoreUserByUpnRequest : Request
{
	private bool? AutoReconcileProxyConflictsField;

	private string NewUserPrincipalNameField;

	private string UserPrincipalNameField;

	[DataMember]
	internal bool? AutoReconcileProxyConflicts
	{
		get
		{
			return AutoReconcileProxyConflictsField;
		}
		set
		{
			AutoReconcileProxyConflictsField = value;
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
