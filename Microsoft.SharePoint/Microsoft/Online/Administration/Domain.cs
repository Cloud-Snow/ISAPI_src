using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "Domain", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class Domain : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private DomainAuthenticationType? AuthenticationField;

	private DomainCapabilities? CapabilitiesField;

	private bool? IsDefaultField;

	private bool? IsInitialField;

	private string NameField;

	private string RootDomainField;

	private DomainStatus? StatusField;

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
	internal DomainAuthenticationType? Authentication
	{
		get
		{
			return AuthenticationField;
		}
		set
		{
			AuthenticationField = value;
		}
	}

	[DataMember]
	internal DomainCapabilities? Capabilities
	{
		get
		{
			return CapabilitiesField;
		}
		set
		{
			CapabilitiesField = value;
		}
	}

	[DataMember]
	internal bool? IsDefault
	{
		get
		{
			return IsDefaultField;
		}
		set
		{
			IsDefaultField = value;
		}
	}

	[DataMember]
	internal bool? IsInitial
	{
		get
		{
			return IsInitialField;
		}
		set
		{
			IsInitialField = value;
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
	internal string RootDomain
	{
		get
		{
			return RootDomainField;
		}
		set
		{
			RootDomainField = value;
		}
	}

	[DataMember]
	internal DomainStatus? Status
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
}
