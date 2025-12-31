namespace Microsoft.SharePoint;

/// <summary>Specifies types of events, for a particular site collection, site, list, folder, or list item, that are auditable by using the <see cref="T:Microsoft.SharePoint.SPAudit" /> class. </summary>
public enum SPAuditEventType
{
	/// <summary>Check-out of the object.</summary>
	CheckOut = 1,
	/// <summary>Check-in of the object. </summary>
	CheckIn = 2,
	/// <summary>Viewing of the object by a user.</summary>
	View = 3,
	/// <summary>Deletion of the object.</summary>
	Delete = 4,
	/// <summary>Changing the properties of an object or creating an object.</summary>
	Update = 5,
	/// <summary>Change in a profile that is associated with the object.</summary>
	ProfileChange = 6,
	/// <summary>Deletion of one of the child objects of the object.</summary>
	ChildDelete = 7,
	/// <summary>Change in the schema of the object.</summary>
	SchemaChange = 8,
	/// <summary>Restoration of an object from the Recycle Bin. </summary>
	Undelete = 10,
	/// <summary>Access of the object as part of a workflow.</summary>
	Workflow = 11,
	/// <summary>Copying of the object.</summary>
	Copy = 12,
	/// <summary>Move of the object.</summary>
	Move = 13,
	/// <summary>A change in the types of events that are audited for the object. </summary>
	AuditMaskChange = 14,
	/// <summary>Search on the object.</summary>
	Search = 15,
	/// <summary>Move of one of the child objects of the object.</summary>
	ChildMove = 16,
	FileFragmentWrite = 17,
	/// <summary>Creation of a user group for a SharePoint site collection. </summary>
	SecGroupCreate = 30,
	/// <summary>Deletion of a group that is associated with a SharePoint site collection. </summary>
	SecGroupDelete = 31,
	/// <summary>Addition of a new member to a group that is associated with a SharePoint site collection. </summary>
	SecGroupMemberAdd = 32,
	/// <summary>Deletion of a member from a group that is associated with a SharePoint site collection. </summary>
	SecGroupMemberDel = 33,
	/// <summary>Creation of a new role (that is, permission level) definition associated with the object.</summary>
	SecRoleDefCreate = 34,
	/// <summary>Removal of a role (that is, permission level) definition associated with the object.</summary>
	SecRoleDefDelete = 35,
	/// <summary>Changing a role (that is, permission level) definition associated with an object.</summary>
	SecRoleDefModify = 36,
	/// <summary>Turning off inheritance of role (that is, permission level) definitions from the parent of the object.</summary>
	SecRoleDefBreakInherit = 37,
	/// <summary>Changing the permissions of a user or group for the object.</summary>
	SecRoleBindUpdate = 38,
	/// <summary>Turning on inheritance of security settings from the parent of the object.</summary>
	SecRoleBindInherit = 39,
	/// <summary>Turning off inheritance of security settings from the parent of the object.</summary>
	SecRoleBindBreakInherit = 40,
	/// <summary>Deletion of audited events that are connected with the object from the SharePoint database.</summary>
	EventsDeleted = 50,
	AppPermissionGrant = 51,
	AppPermissionDelete = 52,
	/// <summary>Custom action or event.</summary>
	Custom = 100
}
