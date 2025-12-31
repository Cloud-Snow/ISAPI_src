using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.UserProfiles;

[ClientCallableType(ServerTypeId = "e85ddcd0-4ec1-4846-97b4-8ba6394de97f")]
public enum SocialDataStoreExceptionCode
{
	SocialListNotFound,
	PersonalSiteNotFound,
	CannotCreatePersonalSite,
	NoSocialFeatures
}
