namespace Microsoft.SharePoint.Taxonomy.ContentTypeSync;

/// <summary>Indicates the status of the syndication of a content type.</summary>
public enum SyndicationStatus
{
	/// <summary />
	None,
	/// <summary />
	Publishing,
	/// <summary />
	TimeStampRetrieving,
	/// <summary />
	PackageRetrieving,
	/// <summary />
	Importing,
	/// <summary />
	ImportingContentType,
	/// <summary />
	ImportingNonContentType,
	/// <summary />
	ContentTypeUnsharing,
	/// <summary />
	PreCheck,
	/// <summary />
	SiteRefreshing,
	/// <summary />
	WorkflowImporting,
	/// <summary />
	ContentTypePolicyDirtyBagUpdating,
	/// <summary />
	ContentTypeSealing,
	/// <summary />
	TimeStampUpdating,
	/// <summary />
	LogTrimming,
	/// <summary />
	LogSynchronizing,
	/// <summary />
	Unpublishing,
	/// <summary />
	Failed,
	/// <summary />
	Succeeded
}
