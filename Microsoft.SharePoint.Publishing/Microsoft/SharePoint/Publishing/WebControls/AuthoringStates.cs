using System;

namespace Microsoft.SharePoint.Publishing.WebControls;

/// <summary>Represents the current state of a page, which is used to determine whether to show a given ConsoleNode.</summary>
[Flags]
public enum AuthoringStates : ulong
{
	/// <summary>Specifies all bits are set to zero (0).</summary>
	EmptyMask = 0uL,
	/// <summary>Specifies to show the action only if the current list item is a publishing page.</summary>
	IsPublishingPageTrue = 1uL,
	/// <summary>Specifies to show the action only if the current list item is not a publishing page.</summary>
	IsPublishingPageFalse = 2uL,
	/// <summary>Specifies to show the action only if the current page has reached its expiration date.</summary>
	PageIsExpiredTrue = 4uL,
	/// <summary>Specifies to show the action only if the current page has not reached its expiration date.</summary>
	PageIsExpiredFalse = 8uL,
	/// <summary>Specifies a checked-out version of the current SPFile exists.</summary>
	CheckedOutVersionExistsTrue = 0x10uL,
	/// <summary>Specifies a checked-out version of the current SPFile does not exist.</summary>
	CheckedOutVersionExistsFalse = 0x20uL,
	/// <summary>Specifies the current SPFile is in a master page gallery.</summary>
	IsMasterPageGalleryFileTrue = 0x40uL,
	/// <summary>Specifies the current SPFile is not in a master page gallery.</summary>
	IsMasterPageGalleryFileFalse = 0x80uL,
	/// <summary>Specifies the current page is in Edit mode.</summary>
	InEditModeTrue = 0x100uL,
	/// <summary>Specifies the current page is not in Edit mode.</summary>
	InEditModeFalse = 0x200uL,
	/// <summary>Specifies the current SPListItem is a list item in a document library.</summary>
	IsDocLibListItemTrue = 0x400uL,
	/// <summary>Specifies the current SPListItem is not a list item in a document library.</summary>
	IsDocLibListItemFalse = 0x800uL,
	/// <summary>Specifies the current SPFile is checked out to the current user.</summary>
	IsCheckedOutToCurrentUserTrue = 0x1000uL,
	/// <summary>Specifies the current SPFile is not checked out to the current user.</summary>
	IsCheckedOutToCurrentUserFalse = 0x2000uL,
	/// <summary>Specifies the current SPFile is checked out to another (not the current) user.</summary>
	IsCheckedOutToOtherUserTrue = 0x4000uL,
	/// <summary>Specifies the current SPFile is not checked out to another user.</summary>
	IsCheckedOutToOtherUserFalse = 0x8000uL,
	/// <summary>Specifies the Publishing feature is enabled in this site (SPWeb).</summary>
	IsPublishingSiteTrue = 0x10000uL,
	/// <summary>Specifies the Publishing feature is not enabled in this site (SPWeb).</summary>
	IsPublishingSiteFalse = 0x20000uL,
	/// <summary>Specifies the page is in the shared view.</summary>
	InSharedView = 0x40000uL,
	/// <summary>Specifies the page is in the personal view.</summary>
	InPersonalView = 0x80000uL,
	/// <summary>Specifies to show the action only if the current version is published.</summary>
	IsMajorVersionTrue = 0x100000uL,
	/// <summary>Specifies to show the action only if the current version is not published.</summary>
	IsMajorVersionFalse = 0x200000uL,
	/// <summary>Specifies to show the action only if the current version is a draft.</summary>
	IsMinorVersionTrue = 0x400000uL,
	/// <summary>Specifies to show the action only if the current version is not a draft.</summary>
	IsMinorVersionFalse = 0x800000uL,
	/// <summary>Specifies the current SPListItem is scheduled.</summary>
	IsScheduledStatusTrue = 0x1000000uL,
	/// <summary>Specifies the current SPListItem is not scheduled.</summary>
	IsScheduledStatusFalse = 0x2000000uL,
	/// <summary>Specifies the current SPListItem is pending approval.</summary>
	IsPendingApprovalTrue = 0x4000000uL,
	/// <summary>Specifies the current SPListItem is not pending approval.</summary>
	IsPendingApprovalFalse = 0x8000000uL,
	/// <summary>Specifies the current page has customizable Web Part zones.</summary>
	PageHasCustomizableZonesTrue = 0x10000000uL,
	/// <summary>Specifies the current page does not have customizable Web Part zones.</summary>
	PageHasCustomizableZonesFalse = 0x20000000uL,
	/// <summary>Specifies the current page has Web Part zonesWebPartZones that can be personalized.</summary>
	PageHasPersonalizableZonesTrue = 0x40000000uL,
	/// <summary>Specifies the current page does not have Web Part zones that can be personalized.</summary>
	PageHasPersonalizableZonesFalse = 0x80000000uL,
	/// <summary>Specifies the Editing tab is visible on the page.</summary>
	EditingMenuEnabled = 0x100000000uL,
	/// <summary>Specifies the Editing tab is not visible on the page.</summary>
	EditingMenuDisabled = 0x200000000uL,
	/// <summary>Specifies to show the action only if the current user has permissions to cancel the existing approval workflow.</summary>
	IsApprovalWorkflowCancelEnabledTrue = 0x400000000uL,
	/// <summary />
	UserWorkflowTaskExistsTrue = 0x800000000uL,
	/// <summary>Specifies active workflows exist for the current SPListItem.</summary>
	ActiveWorkflowsExistTrue = 0x1000000000uL,
	/// <summary>Specifies no active workflows exist for the current SPListItem.</summary>
	ActiveWorkflowsExistFalse = 0x2000000000uL,
	/// <summary>Specifies a default approval workflow is set.</summary>
	IsItemWaitingForApprovalTrue = 0x4000000000uL,
	/// <summary>Specifies no default approval workflow is set.</summary>
	IsApprovalWorkflowRunningFalse = 0x8000000000uL,
	/// <summary>Specifies to show the action only if the current page is the default (welcome) page for the Web site.</summary>
	IsDefaultPageTrue = 0x10000000000uL,
	/// <summary>Specifies to show the action only if the current page is not a default (welcome) page for the Web site.</summary>
	IsDefaultPageFalse = 0x20000000000uL,
	/// <summary>Specifies to show the action only if a save was just performed and there was a conflict.</summary>
	SaveConflictExistsTrue = 0x40000000000uL,
	/// <summary>Specifies to show the action only if a save was not performed, or if the save that was performed did not have a conflict.</summary>
	SaveConflictExistsFalse = 0x80000000000uL,
	/// <summary>Specifies to show the action only if a checked-in version of this file exists in the database.</summary>
	CheckedInVersionExistsTrue = 0x100000000000uL,
	/// <summary>Specifies to show the action only if a checked-in version of this file does not exist in the database.</summary>
	CheckedInVersionExistsFalse = 0x200000000000uL,
	/// <summary>Specifies to show the action only if the page is currently in Web Part design mode.</summary>
	InWebPartDesignModeTrue = 0x400000000000uL,
	/// <summary>Specifies to show the action only if the page is not currently in Web Part design mode.</summary>
	InWebPartDesignModeFalse = 0x800000000000uL,
	/// <summary>Specifies to show the action only if minor versions are enabled in this list.</summary>
	MinorVersionsEnabledTrue = 0x1000000000000uL,
	/// <summary>Specifies to show the action only if minor versions are not enabled in this list.</summary>
	MinorVersionsEnabledFalse = 0x2000000000000uL,
	/// <summary>Specifies to show the action only if checking out a document is required for editing.</summary>
	CheckOutRequiredTrue = 0x4000000000000uL,
	/// <summary>Specifies to show the action only if checking out a document is not required for editing.</summary>
	CheckOutRequiredFalse = 0x8000000000000uL,
	/// <summary>Specifies to show the action only if content approval is enabled in the current Web site.</summary>
	ContentApprovalEnabledTrue = 0x10000000000000uL,
	/// <summary>Specifies to show the action only if content approval is not enabled in the current Web site.</summary>
	ContentApprovalEnabledFalse = 0x20000000000000uL,
	/// <summary>Specifies to show the action only if a default approval workflow is configured on the current list.</summary>
	IsApprovalWorkflowConfiguredTrue = 0x40000000000000uL,
	/// <summary>Specifies to show the action only if a default approval workflow is not configured on the current list.</summary>
	IsApprovalWorkflowConfiguredFalse = 0x80000000000000uL,
	/// <summary>Specifies to show the action only if the current page is a form page.</summary>
	IsFormPageTrue = 0x100000000000000uL,
	/// <summary>Specifies to show the action only if the current page is not a form page.</summary>
	IsFormPageFalse = 0x200000000000000uL,
	/// <summary>Specifies to show the action only if the current page has field controls.</summary>
	PageHasFieldControlsTrue = 0x400000000000000uL,
	/// <summary>Specifies to show the action only if the current page has no field controls.</summary>
	PageHasFieldControlsFalse = 0x800000000000000uL,
	/// <summary>Specifies to show the action only if an approval workflow task exists for the current user.</summary>
	IsApprovalWorkflowTaskActiveForUserTrue = 0x1000000000000000uL,
	/// <summary>Specifies to show the action only if an approval workflow task does not exist for the current user.</summary>
	IsApprovalWorkflowTaskActiveForUserFalse = 0x2000000000000000uL,
	/// <summary>Specifies to show the action only if scheduling is enabled on the Pages list.</summary>
	IsSchedulingEnabledFalse = 0x4000000000000000uL,
	/// <summary />
	IsRibbonAlwaysShownTrue = 9223372036854775808uL,
	/// <summary>Specifies all bits are set to 1 (including conflicting bits).</summary>
	FullMask = ulong.MaxValue
}
