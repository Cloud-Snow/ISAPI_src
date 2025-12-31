using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "ActivateUserRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class ActivateUserRequest : Request
{
	private AccountSkuIdentifier[] AddLicensesField;

	private bool IsUserPasswordResetNeededField;

	private LicenseOption[] LicenseOptionsField;

	private string NewPasswordField;

	private AccountSkuIdentifier[] RemoveLicensesField;

	private User UserField;

	[DataMember]
	internal AccountSkuIdentifier[] AddLicenses
	{
		get
		{
			return AddLicensesField;
		}
		set
		{
			AddLicensesField = value;
		}
	}

	[DataMember]
	internal bool IsUserPasswordResetNeeded
	{
		get
		{
			return IsUserPasswordResetNeededField;
		}
		set
		{
			IsUserPasswordResetNeededField = value;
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
	internal string NewPassword
	{
		get
		{
			return NewPasswordField;
		}
		set
		{
			NewPasswordField = value;
		}
	}

	[DataMember]
	internal AccountSkuIdentifier[] RemoveLicenses
	{
		get
		{
			return RemoveLicensesField;
		}
		set
		{
			RemoveLicensesField = value;
		}
	}

	[DataMember]
	internal User User
	{
		get
		{
			return UserField;
		}
		set
		{
			UserField = value;
		}
	}
}
