using System;

namespace Microsoft.SharePoint.Utilities;

internal interface ISPShareableByLinkObject
{
	SPWeb Web { get; }

	SPListItem Item { get; }

	Guid UniqueId { get; }

	string ProgID { get; }

	bool IsContainer { get; }

	string ShareByLink(bool isReadWrite);

	string ShareByLink(bool isReadWrite, SPShareByLinkHelper.SharingType type);

	string ShareByLink(bool isReadWrite, DateTime? expiration);

	string ShareByLink(bool isReadWrite, SPShareByLinkHelper.SharingType type, DateTime? expiration);

	void UnshareLink(bool isReadWrite);

	void UnshareLink(bool isReadWrite, SPShareByLinkHelper.SharingType type);

	string GetSharingLink(bool isReadWrite);

	string GetSharingLink(bool isReadWrite, SPShareByLinkHelper.SharingType type);

	string GetSharingLink(bool isReadWrite, SPRoleAssignmentCollection roleAssignments);

	string GetSharingLink(bool isReadWrite, SPShareByLinkHelper.SharingType type, SPRoleAssignmentCollection roleAssignments);

	bool CanManageSharingLink(bool isReadWrite);

	bool CanManageSharingLink(bool isReadWrite, SPShareByLinkHelper.SharingType type);

	bool CanGetSharingLink(bool isReadWrite);

	bool CanGetSharingLink(bool isReadWrite, SPShareByLinkHelper.SharingType type);
}
