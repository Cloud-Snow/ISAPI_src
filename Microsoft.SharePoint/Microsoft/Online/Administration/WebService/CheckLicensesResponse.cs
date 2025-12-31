using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "CheckLicensesResponse", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class CheckLicensesResponse : Response
{
	private LicenseErrorDetail[] ReturnValueField;

	[DataMember]
	internal LicenseErrorDetail[] ReturnValue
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
