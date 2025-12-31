using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "InvalidParameterException", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
[KnownType(typeof(InvalidLicenseConfigurationException))]
[KnownType(typeof(InvalidServicePlanException))]
[KnownType(typeof(InvalidSubscriptionStatusException))]
[KnownType(typeof(InvalidUserLicenseException))]
[KnownType(typeof(InvalidUserLicenseOptionException))]
[KnownType(typeof(LicenseQuotaExceededException))]
[KnownType(typeof(ServiceIsNotOfferedException))]
[KnownType(typeof(TenantNotPartnerTypeException))]
internal class InvalidParameterException : MsolAdministrationException
{
	private string ParameterNameField;

	[DataMember]
	internal string ParameterName
	{
		get
		{
			return ParameterNameField;
		}
		set
		{
			ParameterNameField = value;
		}
	}
}
