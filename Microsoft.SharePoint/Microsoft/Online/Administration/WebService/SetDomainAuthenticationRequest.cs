using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "SetDomainAuthenticationRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class SetDomainAuthenticationRequest : Request
{
	private DomainAuthenticationType AuthenticationField;

	private string DomainNameField;

	private DomainFederationSettings FederationSettingsField;

	[DataMember]
	internal DomainAuthenticationType Authentication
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
	internal string DomainName
	{
		get
		{
			return DomainNameField;
		}
		set
		{
			DomainNameField = value;
		}
	}

	[DataMember]
	internal DomainFederationSettings FederationSettings
	{
		get
		{
			return FederationSettingsField;
		}
		set
		{
			FederationSettingsField = value;
		}
	}
}
