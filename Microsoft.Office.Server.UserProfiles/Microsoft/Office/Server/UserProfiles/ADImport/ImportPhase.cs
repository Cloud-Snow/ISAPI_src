namespace Microsoft.Office.Server.UserProfiles.ADImport;

internal enum ImportPhase
{
	None,
	Full,
	Incremental,
	Retry,
	SynchronizationPostProcessing,
	PostSyncOperations
}
