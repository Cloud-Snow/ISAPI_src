namespace Microsoft.Office.RecordsManagement.RecordsRepository;

public enum DocumentRoutingResultType
{
	/// <summary />
	Success,
	/// <summary />
	SuccessToDropOffLibrary,
	/// <summary />
	MissingRequiredProperties,
	/// <summary />
	NoMatchingRules,
	/// <summary />
	DocumentRoutingDisabled,
	/// <summary />
	PermissionDeniedAtDestination,
	/// <summary />
	ParsingDisabledAtDestination,
	/// <summary />
	OriginalSaveLocationIsDocumentSet,
	/// <summary />
	NoEnforcementAtOriginalSaveLocation,
	/// <summary />
	UnknownFailure
}
