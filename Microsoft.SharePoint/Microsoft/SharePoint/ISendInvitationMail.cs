namespace Microsoft.SharePoint;

internal interface ISendInvitationMail
{
	bool SendAnonymousItemSharingMail(string inviterName, string inviteeEmail, string message, string itemName, string anonymousItemLink, string authenticatedItemLink);

	bool SendAuthenticatedItemSharingMail(string inviterName, string inviteeEmail, string message, string itemName, string authenticatedItemLink);

	bool SendSiteSharingMail(string inviterName, string inviteeEmail, string message, string siteName, string authenticatedSiteLink);
}
