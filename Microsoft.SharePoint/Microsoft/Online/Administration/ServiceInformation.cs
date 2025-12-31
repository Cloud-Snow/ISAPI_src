using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;
using System.Xml.Linq;

namespace Microsoft.Online.Administration;

[DataContract(Name = "ServiceInformation", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class ServiceInformation : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private ArrayOfXElement ServiceElementsField;

	private string ServiceInstanceField;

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
	internal ArrayOfXElement ServiceElements
	{
		get
		{
			return ServiceElementsField;
		}
		set
		{
			ServiceElementsField = value;
		}
	}

	[DataMember]
	internal string ServiceInstance
	{
		get
		{
			return ServiceInstanceField;
		}
		set
		{
			ServiceInstanceField = value;
		}
	}
}
