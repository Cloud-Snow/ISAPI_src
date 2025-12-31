using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "SetUserLicensesByUpnRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class SetUserLicensesByUpnRequest : Request
{
	private AccountSkuIdentifier[] AddLicensesField;

	private LicenseOption[] LicenseOptionsField;

	private AccountSkuIdentifier[] RemoveLicensesField;

	private string UserPrincipalNameField;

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
