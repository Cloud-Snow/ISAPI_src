using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "PromoteTenantRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class PromoteTenantRequest : Request
{
	private bool DapEnabledField;

	private string[] ServiceTypesField;

	private CompanyType TenantTypeField;

	[DataMember]
	internal bool DapEnabled
	{
		get
		{
			return DapEnabledField;
		}
		set
		{
			DapEnabledField = value;
		}
	}

	[DataMember]
	internal string[] ServiceTypes
	{
		get
		{
			return ServiceTypesField;
		}
		set
		{
			ServiceTypesField = value;
		}
	}

	[DataMember]
	internal CompanyType TenantType
	{
		get
		{
			return TenantTypeField;
		}
		set
		{
			TenantTypeField = value;
		}
	}
}
