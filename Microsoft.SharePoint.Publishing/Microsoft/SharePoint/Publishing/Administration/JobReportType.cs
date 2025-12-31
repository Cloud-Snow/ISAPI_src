namespace Microsoft.SharePoint.Publishing.Administration;

/// <summary>Enumerates  Job Report types.</summary>
public enum JobReportType
{
	/// <summary>Identifies the job report as the default job report type.</summary>
	Default = 0,
	/// <summary>Identifies the job report as a content deployment job report.</summary>
	ContentDeployment = 0,
	/// <summary>Identifies the job report as a content migration job report.</summary>
	ContentMigration = 1
}
