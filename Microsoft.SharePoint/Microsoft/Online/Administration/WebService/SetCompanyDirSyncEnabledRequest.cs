using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "SetCompanyDirSyncEnabledRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class SetCompanyDirSyncEnabledRequest : Request
{
	private bool EnableDirSyncField;

	[DataMember]
	internal bool EnableDirSync
	{
		get
		{
			return EnableDirSyncField;
		}
		set
		{
			EnableDirSyncField = value;
		}
	}
}
