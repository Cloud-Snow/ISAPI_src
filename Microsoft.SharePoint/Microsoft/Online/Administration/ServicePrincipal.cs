using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "ServicePrincipal", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
[KnownType(typeof(ServicePrincipalExtended))]
internal class ServicePrincipal : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private bool? AccountEnabledField;

	private RedirectUri[] AddressesField;

	private Guid? AppPrincipalIdField;

	private string DisplayNameField;

	private Guid? ObjectIdField;

	private string[] ServicePrincipalNamesField;

	private bool? TrustedForDelegationField;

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
	internal bool? AccountEnabled
	{
		get
		{
			return AccountEnabledField;
		}
		set
		{
			AccountEnabledField = value;
		}
	}

	[DataMember]
	internal RedirectUri[] Addresses
	{
		get
		{
			return AddressesField;
		}
		set
		{
			AddressesField = value;
		}
	}

	[DataMember]
	internal Guid? AppPrincipalId
	{
		get
		{
			return AppPrincipalIdField;
		}
		set
		{
			AppPrincipalIdField = value;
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
	internal string[] ServicePrincipalNames
	{
		get
		{
			return ServicePrincipalNamesField;
		}
		set
		{
			ServicePrincipalNamesField = value;
		}
	}

	[DataMember]
	internal bool? TrustedForDelegation
	{
		get
		{
			return TrustedForDelegationField;
		}
		set
		{
			TrustedForDelegationField = value;
		}
	}
}
