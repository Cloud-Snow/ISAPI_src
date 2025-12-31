namespace Microsoft.SharePoint.Publishing.Administration;

/// <summary>Defines whether temporary files are retained or deleted when migration is finished.</summary>
public enum TemporaryFilesOption
{
	/// <summary>Specifies that temporary files are always deleted.</summary>
	Never,
	/// <summary>Specifies that temporary files are always retained.</summary>
	Always,
	/// <summary>Specifies that temporary files relating to job failure are retained, and that temporary files relating to job success are deleted.</summary>
	Failure
}
