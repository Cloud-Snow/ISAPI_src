using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "LoginUserResponse", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class LoginUserResponse : Response
{
	private AccountSkuDetails[] AccountSkusField;

	private CompanyInformation CompanyInformationField;

	private Domain[] DomainsField;

	private MsolTask[] TasksField;

	private User UserField;

	[DataMember]
	internal AccountSkuDetails[] AccountSkus
	{
		get
		{
			return AccountSkusField;
		}
		set
		{
			AccountSkusField = value;
		}
	}

	[DataMember]
	internal CompanyInformation CompanyInformation
	{
		get
		{
			return CompanyInformationField;
		}
		set
		{
			CompanyInformationField = value;
		}
	}

	[DataMember]
	internal Domain[] Domains
	{
		get
		{
			return DomainsField;
		}
		set
		{
			DomainsField = value;
		}
	}

	[DataMember]
	internal MsolTask[] Tasks
	{
		get
		{
			return TasksField;
		}
		set
		{
			TasksField = value;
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
