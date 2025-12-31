namespace Microsoft.SharePoint.EmailIntegration;

/// <summary>Specifies the outcome of a programmatic request for a management operation concerning an e-mail distribution group.</summary>
public enum RequestStatus
{
	/// <summary>The operation succeeded.</summary>
	Success,
	/// <summary>The operation requires approval which has not yet been granted or denied.</summary>
	PendingApproval,
	/// <summary>The operation requires approval, which was denied.</summary>
	ApprovalDenied,
	/// <summary>A distribution group or user with the specified alias already exists.</summary>
	DuplicateAlias,
	/// <summary>At least one parameter for the operation is invalid.</summary>
	InvalidArgument,
	/// <summary>The directory management service is not configured.</summary>
	ServiceNotConfigured,
	/// <summary>The user context for the calling code lacks access to one or more objects needed for the operation.</summary>
	AccessDenied,
	/// <summary>A server needed for the operation, such as a Lightweight Directory Access Protocol (LDAP) server, is not accessible.</summary>
	ServerUnavailable,
	/// <summary>A specified distribution list or user was not found.</summary>
	ObjectNotFound,
	/// <summary>At least one specified user alias is not valid.</summary>
	InvalidMember,
	/// <summary>The operation failed due to an internal error.</summary>
	InternalError
}
