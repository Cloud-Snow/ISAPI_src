using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "VerifyDomainCapabilityRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class VerifyDomainCapabilityRequest : Request
{
	private DomainCapabilities CapabilitiesField;

	private string DomainNameField;

	[DataMember]
	internal DomainCapabilities Capabilities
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
}
