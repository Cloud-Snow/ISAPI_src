namespace Microsoft.BusinessData.Infrastructure;

/// <summary>Represents an enumeration that stores a list of tags that correspond to the known interface framework exception types.</summary>
public enum StandardExceptionMessageTags
{
	/// <summary>Specifies a generic error message with no additional information.</summary>
	BdcException,
	/// <summary>Specifies an error message parameterized by base message or a metadata object TypeName.</summary>
	GenericMetadataObjectException,
	/// <summary>Specifies an error message parameterized by a metadata object TypeName, a metadata object Name, a metadata object ID, or an field name that is not valid.</summary>
	InvalidMetadataObjectException,
	/// <summary>Specifies an error message parameterized by a metadata object TypeName, a metadata object Name, a metadata object ID, or a duplicate field name.</summary>
	DuplicateMetadataObjectException,
	/// <summary>Specifies an error message parameterized by a metadata object TypeName.</summary>
	ExceededMetadataObjectLimitException,
	/// <summary>Specifies an error message parameterized by a metadata object Name, a metadata object TypeName, or an property name that is not valid.</summary>
	InvalidMetadataObjectPropertyException,
	/// <summary>Specifies an error message parameterized by a metadata object TypeName or search criteria.</summary>
	MetadataObjectNotFoundException,
	/// <summary>Specifies an error message with no parameters.</summary>
	AccessDeniedException,
	/// <summary>Specifies an error message caused by an unknown literal.</summary>
	UnknownLiteral,
	/// <summary>Specifies an error message caused by a metadata object literal.</summary>
	MetadataObjectLiteral
}
