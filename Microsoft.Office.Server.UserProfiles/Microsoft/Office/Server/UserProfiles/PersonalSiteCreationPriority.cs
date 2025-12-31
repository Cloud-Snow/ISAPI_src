using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.UserProfiles;

[ClientCallableType(ServerTypeId = "E9541ADB-93D0-482D-BFD5-62F66B324E48")]
public enum PersonalSiteCreationPriority
{
	Low,
	Medium,
	High
}
