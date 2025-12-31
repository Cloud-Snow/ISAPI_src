using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "UserLicense", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class UserLicense : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private AccountSkuIdentifier AccountSkuField;

	private string AccountSkuIdField;

	private ServiceStatus[] ServiceStatusField;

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
	internal AccountSkuIdentifier AccountSku
	{
		get
		{
			return AccountSkuField;
		}
		set
		{
			AccountSkuField = value;
		}
	}

	[DataMember]
	internal string AccountSkuId
	{
		get
		{
			return AccountSkuIdField;
		}
		set
		{
			AccountSkuIdField = value;
		}
	}

	[DataMember]
	internal ServiceStatus[] ServiceStatus
	{
		get
		{
			return ServiceStatusField;
		}
		set
		{
			ServiceStatusField = value;
		}
	}
}
