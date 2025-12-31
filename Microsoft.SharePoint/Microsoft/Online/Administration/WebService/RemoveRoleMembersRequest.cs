using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "RemoveRoleMembersRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class RemoveRoleMembersRequest : Request
{
	private RoleMember[] RoleMembersField;

	private Guid RoleObjectIdField;

	[DataMember]
	internal RoleMember[] RoleMembers
	{
		get
		{
			return RoleMembersField;
		}
		set
		{
			RoleMembersField = value;
		}
	}

	[DataMember]
	internal Guid RoleObjectId
	{
		get
		{
			return RoleObjectIdField;
		}
		set
		{
			RoleObjectIdField = value;
		}
	}
}
