namespace Microsoft.SharePoint.Administration;

internal enum SPContentDatabaseAddFlags
{
	ForceDeleteLocks = 1,
	AllowUpgrade = 2,
	FlushChangeLog = 4,
	PreserveOldUserExperience = 8,
	ChangeLastModifiedTimeForSync = 0x10,
	SkipIntegrityChecks = 0x20,
	NoB2BSiteUpgrade = 0x40,
	CreateFromScratch = 0x80,
	CreateByMitosis = 0x100,
	BlockNewContentDatabaseWhenMounting = 0x200,
	SkipWebApplicationUpdate = 0x400
}
