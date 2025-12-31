using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "PartnerContract", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class PartnerContract : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private string NameField;

	private Guid ObjectIdField;

	private Guid PartnerContextField;

	private Guid TenantIdField;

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
	internal string Name
	{
		get
		{
			return NameField;
		}
		set
		{
			NameField = value;
		}
	}

	[DataMember]
	internal Guid ObjectId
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
	internal Guid PartnerContext
	{
		get
		{
			return PartnerContextField;
		}
		set
		{
			PartnerContextField = value;
		}
	}

	[DataMember]
	internal Guid TenantId
	{
		get
		{
			return TenantIdField;
		}
		set
		{
			TenantIdField = value;
		}
	}
}
