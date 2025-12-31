using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "Context", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class Context : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private byte[] DataBlobField;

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
	internal byte[] DataBlob
	{
		get
		{
			return DataBlobField;
		}
		set
		{
			DataBlobField = value;
		}
	}
}
