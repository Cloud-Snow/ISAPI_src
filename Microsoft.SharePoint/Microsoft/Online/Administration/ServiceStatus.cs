using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "ServiceStatus", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class ServiceStatus : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private ProvisioningStatus ProvisioningStatusField;

	private ServicePlan ServicePlanField;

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
	internal ProvisioningStatus ProvisioningStatus
	{
		get
		{
			return ProvisioningStatusField;
		}
		set
		{
			ProvisioningStatusField = value;
		}
	}

	[DataMember]
	internal ServicePlan ServicePlan
	{
		get
		{
			return ServicePlanField;
		}
		set
		{
			ServicePlanField = value;
		}
	}
}
