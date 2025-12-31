using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "ListGroupReferencesRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class ListGroupReferencesRequest : Request
{
	private ReferenceSearchDefinition GroupReferenceSearchDefinitionField;

	[DataMember]
	internal ReferenceSearchDefinition GroupReferenceSearchDefinition
	{
		get
		{
			return GroupReferenceSearchDefinitionField;
		}
		set
		{
			GroupReferenceSearchDefinitionField = value;
		}
	}
}
