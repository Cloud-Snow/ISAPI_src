using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "SetUserLicensesRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class SetUserLicensesRequest : Request
{
	private AccountSkuIdentifier[] AddLicensesField;

	private LicenseOption[] LicenseOptionsField;

	private Guid ObjectIdField;

	private AccountSkuIdentifier[] RemoveLicensesField;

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
	internal Guid ObjectId
	{
		get
		{
			return ObjectIdField;
		}
		set
		{
			ObjectIdField = value;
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
}
