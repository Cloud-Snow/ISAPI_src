using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "GetUserViewByNameRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class GetUserViewByNameRequest : Request
{
	private string ViewNameField;

	[DataMember]
	internal string ViewName
	{
		get
		{
			return ViewNameField;
		}
		set
		{
			ViewNameField = value;
		}
	}
}
