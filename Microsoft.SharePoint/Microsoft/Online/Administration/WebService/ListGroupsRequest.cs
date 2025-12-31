using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "ListGroupsRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class ListGroupsRequest : Request
{
	private GroupSearchDefinition GroupSearchDefinitionField;

	[DataMember]
	internal GroupSearchDefinition GroupSearchDefinition
	{
		get
		{
			return GroupSearchDefinitionField;
		}
		set
		{
			GroupSearchDefinitionField = value;
		}
	}
}
