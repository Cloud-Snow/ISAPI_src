using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "GetRoleByNameRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class GetRoleByNameRequest : Request
{
	private string RoleNameField;

	[DataMember]
	internal string RoleName
	{
		get
		{
			return RoleNameField;
		}
		set
		{
			RoleNameField = value;
		}
	}
}
