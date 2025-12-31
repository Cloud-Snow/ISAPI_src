using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "ServicePlan", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class ServicePlan : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private string ServiceNameField;

	private Guid? ServicePlanIdField;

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
	internal string ServiceName
	{
		get
		{
			return ServiceNameField;
		}
		set
		{
			ServiceNameField = value;
		}
	}

	[DataMember]
	internal Guid? ServicePlanId
	{
		get
		{
			return ServicePlanIdField;
		}
		set
		{
			ServicePlanIdField = value;
		}
	}
}
