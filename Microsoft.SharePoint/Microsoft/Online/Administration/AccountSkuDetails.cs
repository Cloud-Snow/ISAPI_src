using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "AccountSkuDetails", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class AccountSkuDetails : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private string AccountNameField;

	private Guid AccountObjectIdField;

	private string AccountSkuIdField;

	private int ActiveUnitsField;

	private int ConsumedUnitsField;

	private ServiceStatus[] ServiceStatusField;

	private Guid SkuIdField;

	private string SkuPartNumberField;

	private Guid[] SubscriptionIdsField;

	private int SuspendedUnitsField;

	private SkuTargetClass TargetClassField;

	private int WarningUnitsField;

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
	internal Guid AccountObjectId
	{
		get
		{
			return AccountObjectIdField;
		}
		set
		{
			AccountObjectIdField = value;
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
	internal int ActiveUnits
	{
		get
		{
			return ActiveUnitsField;
		}
		set
		{
			ActiveUnitsField = value;
		}
	}

	[DataMember]
	internal int ConsumedUnits
	{
		get
		{
			return ConsumedUnitsField;
		}
		set
		{
			ConsumedUnitsField = value;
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

	[DataMember]
	internal Guid SkuId
	{
		get
		{
			return SkuIdField;
		}
		set
		{
			SkuIdField = value;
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

	[DataMember]
	internal Guid[] SubscriptionIds
	{
		get
		{
			return SubscriptionIdsField;
		}
		set
		{
			SubscriptionIdsField = value;
		}
	}

	[DataMember]
	internal int SuspendedUnits
	{
		get
		{
			return SuspendedUnitsField;
		}
		set
		{
			SuspendedUnitsField = value;
		}
	}

	[DataMember]
	internal SkuTargetClass TargetClass
	{
		get
		{
			return TargetClassField;
		}
		set
		{
			TargetClassField = value;
		}
	}

	[DataMember]
	internal int WarningUnits
	{
		get
		{
			return WarningUnitsField;
		}
		set
		{
			WarningUnitsField = value;
		}
	}
}
