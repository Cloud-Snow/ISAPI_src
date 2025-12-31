using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies what kind of actions and events are being audited for a particular site collection, site, list, folder, or list item object. </summary>
[ClientCallableType(Name = "AuditMaskType")]
public enum SPAuditMaskType
{
	/// <summary>No events or actions.</summary>
	None = 0,
	/// <summary>Check out of the object.</summary>
	CheckOut = 1,
	/// <summary>Check in of the object.</summary>
	CheckIn = 2,
	/// <summary>Viewing of the object by a user. </summary>
	View = 4,
	/// <summary>Deletion of the object.</summary>
	[ClientCallableMember(Name = "ObjectDelete")]
	Delete = 8,
	/// <summary>Update of the object. </summary>
	Update = 16,
	/// <summary>Change of a profile.</summary>
	ProfileChange = 32,
	/// <summary>Deletion of one of the object's child objects.</summary>
	ChildDelete = 64,
	/// <summary>Change of the object's schema.</summary>
	SchemaChange = 128,
	/// <summary>Change in a security configuration for the object.</summary>
	SecurityChange = 256,
	/// <summary>Reversal of the deletion of the object. </summary>
	Undelete = 512,
	/// <summary>Use of the object in a workflow task. </summary>
	Workflow = 1024,
	/// <summary>Copying the object.</summary>
	Copy = 2048,
	/// <summary>Move of the object.</summary>
	Move = 4096,
	/// <summary>Search of the object.</summary>
	Search = 8192,
	/// <summary>All types of events and actions.</summary>
	All = -1
}
