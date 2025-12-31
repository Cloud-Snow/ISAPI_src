using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "CompanySettings", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class CompanySettings : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private bool? SelfServePasswordResetEnabledField;

	public ExtensionDataObject ExtensionData
	{
		get
		{
			return extensionDataField;
		}
		set
		{
			extensionDataField = value;
		}
	}

	[DataMember]
	internal bool? SelfServePasswordResetEnabled
	{
		get
		{
			return SelfServePasswordResetEnabledField;
		}
		set
		{
			SelfServePasswordResetEnabledField = value;
		}
	}
}
