using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "Group", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class Group : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private string CommonNameField;

	private string DescriptionField;

	private string DisplayNameField;

	private string EmailAddressField;

	private ValidationError[] ErrorsField;

	private GroupType? GroupTypeField;

	private bool? IsSystemField;

	private DateTime? LastDirSyncTimeField;

	private string ManagedByField;

	private Guid? ObjectIdField;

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
	internal string Description
	{
		get
		{
			return DescriptionField;
		}
		set
		{
			DescriptionField = value;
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
	internal ValidationError[] Errors
	{
		get
		{
			return ErrorsField;
		}
		set
		{
			ErrorsField = value;
		}
	}

	[DataMember]
	internal GroupType? GroupType
	{
		get
		{
			return GroupTypeField;
		}
		set
		{
			GroupTypeField = value;
		}
	}

	[DataMember]
	internal bool? IsSystem
	{
		get
		{
			return IsSystemField;
		}
		set
		{
			IsSystemField = value;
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
	internal string ManagedBy
	{
		get
		{
			return ManagedByField;
		}
		set
		{
			ManagedByField = value;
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
