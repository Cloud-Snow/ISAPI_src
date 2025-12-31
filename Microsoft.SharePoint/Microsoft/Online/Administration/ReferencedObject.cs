using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "ReferencedObject", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class ReferencedObject : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private string CommonNameField;

	private string DisplayNameField;

	private string EmailAddressField;

	private bool? IsLicensedField;

	private DateTime? LastDirSyncTimeField;

	private Guid? ObjectIdField;

	private ReferencedObjectType ObjectTypeField;

	private ProvisioningStatus? OverallProvisioningStatusField;

	private ValidationStatus? ValidationStatusField;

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
	internal string CommonName
	{
		get
		{
			return CommonNameField;
		}
		set
		{
			CommonNameField = value;
		}
	}

	[DataMember]
	internal string DisplayName
	{
		get
		{
			return DisplayNameField;
		}
		set
		{
			DisplayNameField = value;
		}
	}

	[DataMember]
	internal string EmailAddress
	{
		get
		{
			return EmailAddressField;
		}
		set
		{
			EmailAddressField = value;
		}
	}

	[DataMember]
	internal bool? IsLicensed
	{
		get
		{
			return IsLicensedField;
		}
		set
		{
			IsLicensedField = value;
		}
	}

	[DataMember]
	internal DateTime? LastDirSyncTime
	{
		get
		{
			return LastDirSyncTimeField;
		}
		set
		{
			LastDirSyncTimeField = value;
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
	internal ReferencedObjectType ObjectType
	{
		get
		{
			return ObjectTypeField;
		}
		set
		{
			ObjectTypeField = value;
		}
	}

	[DataMember]
	internal ProvisioningStatus? OverallProvisioningStatus
	{
		get
		{
			return OverallProvisioningStatusField;
		}
		set
		{
			OverallProvisioningStatusField = value;
		}
	}

	[DataMember]
	internal ValidationStatus? ValidationStatus
	{
		get
		{
			return ValidationStatusField;
		}
		set
		{
			ValidationStatusField = value;
		}
	}
}
