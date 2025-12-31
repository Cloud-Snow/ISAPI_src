using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "SetCompanyContactInformationRequest", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
internal class SetCompanyContactInformationRequest : Request
{
	private string[] MarketingNotificationEmailsField;

	private string[] TechnicalNotificationEmailsField;

	[DataMember]
	internal string[] MarketingNotificationEmails
	{
		get
		{
			return MarketingNotificationEmailsField;
		}
		set
		{
			MarketingNotificationEmailsField = value;
		}
	}

	[DataMember]
	internal string[] TechnicalNotificationEmails
	{
		get
		{
			return TechnicalNotificationEmailsField;
		}
		set
		{
			TechnicalNotificationEmailsField = value;
		}
	}
}
