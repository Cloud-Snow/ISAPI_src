using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "RestoreUserRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class RestoreUserRequest : Request
{
	private bool? AutoReconcileProxyConflictsField;

	private string NewUserPrincipalNameField;

	private Guid ObjectIdField;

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
