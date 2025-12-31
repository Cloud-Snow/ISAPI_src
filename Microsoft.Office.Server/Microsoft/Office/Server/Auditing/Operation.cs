namespace Microsoft.Office.Server.Auditing;

/// <summary>This class and its members are reserved for internal use and are not intended to be used in your code.</summary>
public enum Operation : byte
{
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	None,
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	Create,
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	Read,
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	Update,
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	Delete,
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	Execute,
	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	EscalatePrivilege
}
