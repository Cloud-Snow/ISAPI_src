using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "InvalidUserLicenseException", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
[KnownType(typeof(InvalidSubscriptionStatusException))]
[KnownType(typeof(LicenseQuotaExceededException))]
internal class InvalidUserLicenseException : InvalidParameterException
{
	private string AccountField;

	private string SkuField;

	private Guid? SubscriptionIdField;

	[DataMember]
	internal string Account
	{
		get
		{
			return AccountField;
		}
		set
		{
			AccountField = value;
		}
	}

	[DataMember]
	internal string Sku
	{
		get
		{
			return SkuField;
		}
		set
		{
			SkuField = value;
		}
	}

	[DataMember]
	internal Guid? SubscriptionId
	{
		get
		{
			return SubscriptionIdField;
		}
		set
		{
			SubscriptionIdField = value;
		}
	}
}
