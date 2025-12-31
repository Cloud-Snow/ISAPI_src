using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "ServicePrincipalCredential", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class ServicePrincipalCredential : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private DateTime? EndDateField;

	private Guid? KeyGroupIdField;

	private Guid? KeyIdField;

	private DateTime? StartDateField;

	private ServicePrincipalCredentialType TypeField;

	private ServicePrincipalCredentialUsage? UsageField;

	private string ValueField;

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
	internal DateTime? EndDate
	{
		get
		{
			return EndDateField;
		}
		set
		{
			EndDateField = value;
		}
	}

	[DataMember]
	internal Guid? KeyGroupId
	{
		get
		{
			return KeyGroupIdField;
		}
		set
		{
			KeyGroupIdField = value;
		}
	}

	[DataMember]
	internal Guid? KeyId
	{
		get
		{
			return KeyIdField;
		}
		set
		{
			KeyIdField = value;
		}
	}

	[DataMember]
	internal DateTime? StartDate
	{
		get
		{
			return StartDateField;
		}
		set
		{
			StartDateField = value;
		}
	}

	[DataMember]
	internal ServicePrincipalCredentialType Type
	{
		get
		{
			return TypeField;
		}
		set
		{
			TypeField = value;
		}
	}

	[DataMember]
	internal ServicePrincipalCredentialUsage? Usage
	{
		get
		{
			return UsageField;
		}
		set
		{
			UsageField = value;
		}
	}

	[DataMember]
	internal string Value
	{
		get
		{
			return ValueField;
		}
		set
		{
			ValueField = value;
		}
	}
}
