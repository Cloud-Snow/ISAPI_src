using Microsoft.SharePoint.Client;

namespace Microsoft.SharePoint;

/// <summary>Specifies the type of event that has occurred for a Windows SharePoint Services object.</summary>
[ClientCallableType(Name = "EventReceiverType")]
[SubsetCallableType]
public enum SPEventReceiverType
{
	/// <summary>Invalid.</summary>
	InvalidReceiver = -1,
	/// <summary>An item is being added.</summary>
	ItemAdding = 1,
	/// <summary>An item is being updated.</summary>
	ItemUpdating = 2,
	/// <summary>An item is being deleted.</summary>
	ItemDeleting = 3,
	/// <summary>An item is being checked in.</summary>
	ItemCheckingIn = 4,
	/// <summary>An item is being checked out.</summary>
	ItemCheckingOut = 5,
	/// <summary>An item is being unchecked out.</summary>
	ItemUncheckingOut = 6,
	/// <summary>An attachment is being added to the item.</summary>
	ItemAttachmentAdding = 7,
	/// <summary>An attachment is being removed from the item.</summary>
	ItemAttachmentDeleting = 8,
	/// <summary>A file is being moved.</summary>
	ItemFileMoving = 9,
	ItemVersionDeleting = 11,
	/// <summary>A field is being added.</summary>
	FieldAdding = 101,
	/// <summary>A field is being updated.</summary>
	FieldUpdating = 102,
	/// <summary>A field is being removed.</summary>
	FieldDeleting = 103,
	ListAdding = 104,
	ListDeleting = 105,
	/// <summary>A site collection is being deleted.</summary>
	SiteDeleting = 201,
	/// <summary>A site is being deleted.</summary>
	WebDeleting = 202,
	/// <summary>A site is being moved.</summary>
	WebMoving = 203,
	WebAdding = 204,
	GroupAdding = 301,
	GroupUpdating = 302,
	GroupDeleting = 303,
	GroupUserAdding = 304,
	GroupUserDeleting = 305,
	RoleDefinitionAdding = 306,
	RoleDefinitionUpdating = 307,
	RoleDefinitionDeleting = 308,
	RoleAssignmentAdding = 309,
	RoleAssignmentDeleting = 310,
	InheritanceBreaking = 311,
	InheritanceResetting = 312,
	WorkflowStarting = 501,
	/// <summary>An item was added.</summary>
	ItemAdded = 10001,
	/// <summary>An item was updated.</summary>
	ItemUpdated = 10002,
	/// <summary>An item was deleted.</summary>
	ItemDeleted = 10003,
	/// <summary>An item was checked in.</summary>
	ItemCheckedIn = 10004,
	/// <summary>An item was checked out.</summary>
	ItemCheckedOut = 10005,
	/// <summary>An item was unchecked out.</summary>
	ItemUncheckedOut = 10006,
	/// <summary>An attachment was added to the item.</summary>
	ItemAttachmentAdded = 10007,
	/// <summary>An attachment was removed from the item.</summary>
	ItemAttachmentDeleted = 10008,
	/// <summary>A file was moved.</summary>
	ItemFileMoved = 10009,
	/// <summary>A file was converted.</summary>
	ItemFileConverted = 10010,
	ItemVersionDeleted = 10011,
	/// <summary>A field was added.</summary>
	FieldAdded = 10101,
	/// <summary>A field was updated.</summary>
	FieldUpdated = 10102,
	/// <summary>A field was removed.</summary>
	FieldDeleted = 10103,
	ListAdded = 10104,
	ListDeleted = 10105,
	/// <summary>A site collection was deleted.</summary>
	SiteDeleted = 10201,
	/// <summary>A site was deleted.</summary>
	WebDeleted = 10202,
	WebRestored = 10205,
	/// <summary>A site was moved.</summary>
	WebMoved = 10203,
	WebProvisioned = 10204,
	GroupAdded = 10301,
	GroupUpdated = 10302,
	GroupDeleted = 10303,
	GroupUserAdded = 10304,
	GroupUserDeleted = 10305,
	RoleDefinitionAdded = 10306,
	RoleDefinitionUpdated = 10307,
	RoleDefinitionDeleted = 10308,
	RoleAssignmentAdded = 10309,
	RoleAssignmentDeleted = 10310,
	InheritanceBroken = 10311,
	InheritanceReset = 10312,
	WorkflowStarted = 10501,
	WorkflowPostponed = 10502,
	WorkflowCompleted = 10503,
	EntityInstanceAdded = 10601,
	EntityInstanceUpdated = 10602,
	EntityInstanceDeleted = 10603,
	AppInstalled = 10701,
	AppUpgraded = 10702,
	AppUninstalling = 10703,
	/// <summary>The list received an e-mail message.</summary>
	EmailReceived = 20000,
	/// <summary>The list received a context event.</summary>
	ContextEvent = 32766
}
