using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "Subscription", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class Subscription : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private DateTime? DateCreatedField;

	private DateTime? NextLifecycleDateField;

	private Guid? ObjectIdField;

	private Guid? OcpSubscriptionIdField;

	private ServiceStatus[] ServiceStatusField;

	private Guid? SkuIdField;

	private string SkuPartNumberField;

	private SubscriptionStatus StatusField;

	private int TotalLicensesField;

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
	internal DateTime? DateCreated
	{
		get
		{
			return DateCreatedField;
		}
		set
		{
			DateCreatedField = value;
		}
	}

	[DataMember]
	internal DateTime? NextLifecycleDate
	{
		get
		{
			return NextLifecycleDateField;
		}
		set
		{
			NextLifecycleDateField = value;
		}
	}

	[DataMember]
	internal Guid? ObjectId
	{
		get
		{
			return ObjectIdField;
		}
		set
		{
			ObjectIdField = value;
		}
	}

	[DataMember]
	internal Guid? OcpSubscriptionId
	{
		get
		{
			return OcpSubscriptionIdField;
		}
		set
		{
			OcpSubscriptionIdField = value;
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
	internal Guid? SkuId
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
	internal SubscriptionStatus Status
	{
		get
		{
			return StatusField;
		}
		set
		{
			StatusField = value;
		}
	}

	[DataMember]
	internal int TotalLicenses
	{
		get
		{
			return TotalLicensesField;
		}
		set
		{
			TotalLicensesField = value;
		}
	}
}
