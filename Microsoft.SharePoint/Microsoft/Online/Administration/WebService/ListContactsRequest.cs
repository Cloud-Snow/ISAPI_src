using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "ListContactsRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class ListContactsRequest : Request
{
	private ContactSearchDefinition ContactSearchDefinitionField;

	[DataMember]
	internal ContactSearchDefinition ContactSearchDefinition
	{
		get
		{
			return ContactSearchDefinitionField;
		}
		set
		{
			ContactSearchDefinitionField = value;
		}
	}
}
