using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration;

[DataContract(Name = "DomainFederationSettings", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class DomainFederationSettings : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private string ActiveLogOnUriField;

	private string FederationBrandNameField;

	private string IssuerUriField;

	private string LogOffUriField;

	private string MetadataExchangeUriField;

	private string NextSigningCertificateField;

	private string PassiveLogOnUriField;

	private AuthenticationProtocol? PreferredAuthenticationProtocolField;

	private string SigningCertificateField;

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
	internal string ActiveLogOnUri
	{
		get
		{
			return ActiveLogOnUriField;
		}
		set
		{
			ActiveLogOnUriField = value;
		}
	}

	[DataMember]
	internal string FederationBrandName
	{
		get
		{
			return FederationBrandNameField;
		}
		set
		{
			FederationBrandNameField = value;
		}
	}

	[DataMember]
	internal string IssuerUri
	{
		get
		{
			return IssuerUriField;
		}
		set
		{
			IssuerUriField = value;
		}
	}

	[DataMember]
	internal string LogOffUri
	{
		get
		{
			return LogOffUriField;
		}
		set
		{
			LogOffUriField = value;
		}
	}

	[DataMember]
	internal string MetadataExchangeUri
	{
		get
		{
			return MetadataExchangeUriField;
		}
		set
		{
			MetadataExchangeUriField = value;
		}
	}

	[DataMember]
	internal string NextSigningCertificate
	{
		get
		{
			return NextSigningCertificateField;
		}
		set
		{
			NextSigningCertificateField = value;
		}
	}

	[DataMember]
	internal string PassiveLogOnUri
	{
		get
		{
			return PassiveLogOnUriField;
		}
		set
		{
			PassiveLogOnUriField = value;
		}
	}

	[DataMember]
	internal AuthenticationProtocol? PreferredAuthenticationProtocol
	{
		get
		{
			return PreferredAuthenticationProtocolField;
		}
		set
		{
			PreferredAuthenticationProtocolField = value;
		}
	}

	[DataMember]
	internal string SigningCertificate
	{
		get
		{
			return SigningCertificateField;
		}
		set
		{
			SigningCertificateField = value;
		}
	}
}
