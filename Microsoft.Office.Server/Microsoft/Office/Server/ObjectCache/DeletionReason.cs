namespace Microsoft.Office.Server.ObjectCache;

public enum DeletionReason
{
	/// <summary />
	UserRequest,
	/// <summary />
	ParentDeleted,
	/// <summary />
	Trim,
	/// <summary />
	Expired
}
