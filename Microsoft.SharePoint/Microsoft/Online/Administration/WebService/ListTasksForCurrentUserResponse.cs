using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "ListTasksForCurrentUserResponse", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class ListTasksForCurrentUserResponse : Response
{
	private MsolTask[] ReturnValueField;

	[DataMember]
	internal MsolTask[] ReturnValue
	{
		get
		{
			return ReturnValueField;
		}
		set
		{
			ReturnValueField = value;
		}
	}
}
