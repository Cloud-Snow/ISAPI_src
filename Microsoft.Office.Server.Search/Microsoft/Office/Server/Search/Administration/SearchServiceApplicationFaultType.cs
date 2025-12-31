using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Search.Administration;

[DataContract(Namespace = "http://www.microsoft.com/sharepoint/search/KnownTypes/2008/08")]
public enum SearchServiceApplicationFaultType
{
	/// <summary />
	[EnumMember]
	SpecialTerm_NotFound,
	/// <summary />
	[EnumMember]
	SpecialTerm_DuplicateError,
	/// <summary />
	[EnumMember]
	Synonym_NotFound,
	/// <summary />
	[EnumMember]
	BestBet_NotFound,
	/// <summary />
	[EnumMember]
	BestBet_OrderDuplicationError,
	/// <summary />
	[EnumMember]
	AllNoiseQuery,
	/// <summary />
	[EnumMember]
	SearchServiceNotFound,
	/// <summary />
	[EnumMember]
	QueryMalformed,
	/// <summary />
	[EnumMember]
	ScopeNotFound,
	/// <summary />
	[EnumMember]
	InvalidProperty,
	/// <summary />
	[EnumMember]
	OnlyExcludedTerms,
	/// <summary />
	[EnumMember]
	RankingModelNotFound,
	/// <summary />
	[EnumMember]
	UnSupportedTopology,
	/// <summary />
	[EnumMember]
	FASTSearchQuery,
	/// <summary />
	[EnumMember]
	Timeout,
	[EnumMember]
	ExtendedConnectorApplicaion,
	[EnumMember]
	PartitionOptionsMismatch,
	[EnumMember]
	TooComplexQueryException,
	[EnumMember]
	QueryThrottled,
	[EnumMember]
	InternalError,
	[EnumMember]
	QueryTransformInvalidProperty,
	[EnumMember]
	QueryConfigurationImportException,
	[EnumMember]
	ApplicationSpecific,
	[EnumMember]
	DiscoveryFederatedSourceNotFound,
	[EnumMember]
	RemoteSharepointSourceFault,
	[EnumMember]
	TenantSiteCollectionMismatchException,
	[EnumMember]
	InvalidNameException,
	[EnumMember]
	InvalidPropertyTypeException,
	[EnumMember]
	CouldNotModifySchemaException,
	[EnumMember]
	InvalidMappingException,
	[EnumMember]
	ObjectNotFoundException,
	[EnumMember]
	PropertyIsReadOnlyException,
	[EnumMember]
	PropertyCannotHaveMappingsException,
	[EnumMember]
	InvalidManagedPropertyValue,
	[EnumMember]
	ArgumentNullException,
	[EnumMember]
	UnauthorizedAccessException,
	[EnumMember]
	DatabaseException,
	[EnumMember]
	SchemaExportException,
	[EnumMember]
	SchemaImportException,
	[EnumMember]
	NotSupported,
	[EnumMember]
	QueryPropertyOutOfRange
}
