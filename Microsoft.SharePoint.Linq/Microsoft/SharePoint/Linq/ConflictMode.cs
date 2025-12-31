namespace Microsoft.SharePoint.Linq;

/// <summary>Specifies when an attempt to submit changes to a list should be stopped and rolled back.</summary>
public enum ConflictMode
{
	/// <summary>Attempt all changes and, when done, if there have been any concurrency conflicts, throw a <see cref="T:Microsoft.SharePoint.Linq.ChangeConflictException" /> exception, populate <see cref="P:Microsoft.SharePoint.Linq.DataContext.ChangeConflicts" />,  and rollback all changes.</summary>
	ContinueOnConflict,
	/// <summary>Throw a <see cref="T:Microsoft.SharePoint.Linq.ChangeConflictException" /> exception when the first concurrency change conflict is found, stop making changes, populate <see cref="P:Microsoft.SharePoint.Linq.DataContext.ChangeConflicts" />, and rollback all changes that were made to that point.</summary>
	FailOnFirstConflict
}
