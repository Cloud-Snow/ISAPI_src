using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "LicenseQuotaExceededException", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class LicenseQuotaExceededException : InvalidUserLicenseException
{
	private int? ConsumedLicensesField;

	private int? TotalLicensesField;

	[DataMember]
	internal int? ConsumedLicenses
	{
		get
		{
			return ConsumedLicensesField;
		}
		set
		{
			ConsumedLicensesField = value;
		}
	}

	[DataMember]
	internal int? TotalLicenses
	{
		get
		{
			return TotalLicensesField;
		}
		set
		{
			TotalLicensesField = value;
		}
	}
}
