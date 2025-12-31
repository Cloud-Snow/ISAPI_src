using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "NavigateServicePrincipalResultsRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class NavigateServicePrincipalResultsRequest : Request
{
	private byte[] ListContextField;

	private Page PageToNavigateField;

	[DataMember]
	internal byte[] ListContext
	{
		get
		{
			return ListContextField;
		}
		set
		{
			ListContextField = value;
		}
	}

	[DataMember]
	internal Page PageToNavigate
	{
		get
		{
			return PageToNavigateField;
		}
		set
		{
			PageToNavigateField = value;
		}
	}
}
