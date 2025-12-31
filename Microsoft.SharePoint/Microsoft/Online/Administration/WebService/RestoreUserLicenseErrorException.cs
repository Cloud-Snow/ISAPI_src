using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "RestoreUserLicenseErrorException", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class RestoreUserLicenseErrorException : DataOperationException
{
	private AccountSkuIdentifier[] LicensesField;

	[DataMember]
	internal AccountSkuIdentifier[] Licenses
	{
		get
		{
			return LicensesField;
		}
		set
		{
			LicensesField = value;
		}
	}
}
