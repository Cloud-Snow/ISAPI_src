using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "RestoreUserByUpnResponse", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class RestoreUserByUpnResponse : Response
{
	private User ReturnValueField;

	[DataMember]
	internal User ReturnValue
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
