using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "AddServicePrincipalRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class AddServicePrincipalRequest : Request
{
	private bool? AccountEnabledField;

	private RedirectUri[] AddressesField;

	private Guid? AppPrincipalIdField;

	private ServicePrincipalCredential[] CredentialsField;

	private string DisplayNameField;

	private string[] ServicePrincipalNamesField;

	private bool? TrustedForDelegationField;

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
	internal ServicePrincipalCredential[] Credentials
	{
		get
		{
			return CredentialsField;
		}
		set
		{
			CredentialsField = value;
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
