using System;

namespace Microsoft.SharePoint.Administration;

[Serializable]
public class SPMigrationWorkItemPayload
{
	[NonSerialized]
	public const int currentVersion = 3;

	public int version = 3;

	public string azureContainerSourceUri = string.Empty;

	public string azureContainerManifestUri = string.Empty;

	public string azureQueueReportUri = string.Empty;

	public string siteUrl = string.Empty;

	public Guid jobId;

	public Guid lastObjectId = Guid.Empty;

	public string lastManifestContentMD5 = string.Empty;

	public string lastManifestFilename = string.Empty;

	public int totalLastObjectRetryCount;

	public int totalJobRetryCount;

	public IngestionTaskKey ingestionKey;

	public DateTime? lastProcessingHeartBeat;
}
