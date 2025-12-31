using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "CheckLicensesRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class CheckLicensesRequest : Request
{
	private AccountSkuIdentifier[] LicenseAssignmentField;

	private LicenseOption[] LicenseOptionsField;

	private string UsageLocationField;

	private string UserPrincipalNameField;

	[DataMember]
	internal AccountSkuIdentifier[] LicenseAssignment
	{
		get
		{
			return LicenseAssignmentField;
		}
		set
		{
			LicenseAssignmentField = value;
		}
	}

	[DataMember]
	internal LicenseOption[] LicenseOptions
	{
		get
		{
			return LicenseOptionsField;
		}
		set
		{
			LicenseOptionsField = value;
		}
	}

	[DataMember]
	internal string UsageLocation
	{
		get
		{
			return UsageLocationField;
		}
		set
		{
			UsageLocationField = value;
		}
	}

	[DataMember]
	internal string UserPrincipalName
	{
		get
		{
			return UserPrincipalNameField;
		}
		set
		{
			UserPrincipalNameField = value;
		}
	}
}
