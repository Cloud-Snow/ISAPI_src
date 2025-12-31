namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents an enumeration of stages for a user profile synchronization job.</summary>
public enum SynchronizationStage
{
	/// <summary />
	None,
	/// <summary />
	StartSynchronization,
	/// <summary />
	ActiveDirectoryImport,
	/// <summary />
	LdapDirectoryImport,
	/// <summary />
	MossImport,
	/// <summary />
	ActiveDirectorySync,
	/// <summary />
	LdapDirectorySync,
	ActiveDirectoryResourceSync,
	/// <summary />
	StartExportSteps,
	/// <summary />
	MossExport,
	/// <summary />
	MossSync,
	/// <summary />
	LdapDirectoryExport,
	/// <summary />
	ActiveDirectoryExport,
	/// <summary />
	LdapDirectoryConfirmingImport,
	/// <summary />
	ActiveDirectoryConfirmingImport,
	/// <summary />
	BusinessDataCatalogImport,
	/// <summary />
	BusinessDataCatalogSync,
	/// <summary />
	MossFinalExport,
	ActiveDirectoryFullImport,
	ActiveDirectoryFullSync,
	ActiveDirectoryResourceFullSync,
	LdapDirectoryFullImport,
	LdapDirectoryFullSync,
	MossFullImport,
	MossFullSync,
	BusinessDataCatalogFullImport,
	BusinessDataCatalogFullSync,
	PreProcessing,
	PostProcessing
}
