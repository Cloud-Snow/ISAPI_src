using System;

namespace Microsoft.SharePoint.Administration;

internal interface ISPWnsConfigurationSettings
{
	long MaxAlertsPerListForUser { get; set; }

	Uri AuthTokenUrl { get; set; }

	string ChannelScope { get; set; }

	string ClientId { get; set; }

	string ClientSecretInternal { get; }

	string ClientSecret { set; }

	uint MaxAuthFailureRetries { get; }

	uint MaxConnectionFailureRetries { get; }

	uint DefaultContinueAfterSeconds { get; }

	uint MinContinueAfterSeconds { get; }

	uint MaxContinueAfterSeconds { get; }

	uint NotificationBatchSize { get; }

	uint NotificationBatchTimeout { get; }
}
