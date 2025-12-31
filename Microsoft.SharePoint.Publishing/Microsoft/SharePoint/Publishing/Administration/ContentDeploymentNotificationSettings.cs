using System;

namespace Microsoft.SharePoint.Publishing.Administration;

/// <summary>Enumerates settings that are available for content deployment notifications.</summary>
[Flags]
public enum ContentDeploymentNotificationSettings
{
	/// <summary>Specifies that e-mail notifications should not be sent when a job succeeds or fails.</summary>
	None = 0,
	/// <summary>Specifies that an e-mail notification should be sent if a content deployment job fails.</summary>
	SendEmailOnFailure = 1,
	/// <summary>Specifies that an e-mail notification should be sent if a content deployment job succeeds.</summary>
	SendEmailOnSuccess = 2,
	/// <summary />
	SendEmailOnAlways = 3
}
