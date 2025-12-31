using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "SetCompanySettingsRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class SetCompanySettingsRequest : Request
{
	private CompanySettings SettingsField;

	[DataMember]
	internal CompanySettings Settings
	{
		get
		{
			return SettingsField;
		}
		set
		{
			SettingsField = value;
		}
	}
}
