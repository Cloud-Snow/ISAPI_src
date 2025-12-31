using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "RedirectUri", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class RedirectUri : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private string AddressField;

	private AddressType AddressTypeField;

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
	internal string Address
	{
		get
		{
			return AddressField;
		}
		set
		{
			AddressField = value;
		}
	}

	[DataMember]
	internal AddressType AddressType
	{
		get
		{
			return AddressTypeField;
		}
		set
		{
			AddressTypeField = value;
		}
	}
}
