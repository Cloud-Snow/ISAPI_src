using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "RoleMemberSearchDefinition", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class RoleMemberSearchDefinition : SearchDefinition
{
	private string[] IncludedPropertiesField;

	private Guid RoleObjectIdField;

	[DataMember]
	internal string[] IncludedProperties
	{
		get
		{
			return IncludedPropertiesField;
		}
		set
		{
			IncludedPropertiesField = value;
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
