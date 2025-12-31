using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "AccountSkuIdentifier", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class AccountSkuIdentifier : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private string AccountNameField;

	private string SkuPartNumberField;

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
	internal string AccountName
	{
		get
		{
			return AccountNameField;
		}
		set
		{
			AccountNameField = value;
		}
	}

	[DataMember]
	internal string SkuPartNumber
	{
		get
		{
			return SkuPartNumberField;
		}
		set
		{
			SkuPartNumberField = value;
		}
	}
}
