using System.Collections.Generic;
using System.Runtime.Serialization;
using Microsoft.Office.Server.Search.EmailDigest.Common;

namespace Microsoft.Office.Server.Search.EmailDigest.ViralNotification;

[DataContract]
internal class ViralNotificationContent : Microsoft.Office.Server.Search.EmailDigest.Common.ContentBase
{
	[DataMember]
	internal Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralEmailType ViralEmailType;

	[DataMember]
	internal override Dictionary<string, string> CommonStrings => Microsoft.Office.Server.Search.EmailDigest.ViralNotification.ViralNotificationUtils.CommonStrings();

	[DataMember]
	internal string ViralLinkToDelve { get; set; }

	[DataMember]
	internal string ViralServiceName { get; set; }

	[DataMember]
	internal string LinkToLearnMoreDelve { get; set; }

	[DataMember]
	internal string EmailHeaderText { get; set; }

	[DataMember]
	internal string ViralIntroText { get; set; }

	[DataMember]
	internal string ViralSeeDelveText { get; set; }

	[DataMember]
	internal string ViralUnsubscribeText { get; set; }

	[DataMember]
	internal string ViralMicrosoftText { get; set; }

	[DataMember]
	internal string ViralLearnMoreText { get; set; }

	[DataMember]
	internal Microsoft.Office.Server.Search.EmailDigest.Common.EmailXsltBase ViralEmailXslt { get; set; }

	[DataMember]
	internal Microsoft.Office.Server.Search.EmailDigest.Common.DelveIcon ViralDelveIcon { get; set; }
}
