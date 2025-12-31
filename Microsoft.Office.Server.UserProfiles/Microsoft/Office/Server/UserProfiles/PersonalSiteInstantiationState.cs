using Microsoft.SharePoint.Client;

namespace Microsoft.Office.Server.UserProfiles;

[ClientCallableType(ServerTypeId = "C108DFD6-CB66-43E3-954B-C91F3F10B50C")]
public enum PersonalSiteInstantiationState
{
	Uninitialized = 0,
	Enqueued = 1,
	Created = 2,
	Deleted = 3,
	PermissionsGeneralFailure = 4096,
	PermissionsUPANotGranted = 4097,
	PermissionsUserNotLicensed = 4098,
	PermissionsSelfServiceSiteCreationDisabled = 4099,
	PermissionsNoMySitesInPeopleLight = 4100,
	PermissionsEmptyHostUrl = 4101,
	PermissionsHostFailedToInitializePersonalSiteContext = 4102,
	ErrorGeneralFailure = 8192,
	ErrorManagedPathDoesNotExist = 8193,
	ErrorLanguageNotInstalled = 8194,
	ErrorPartialCreate = 8195,
	ErrorPersonalSiteAlreadyExists = 8196,
	ErrorRootSiteNotPresent = 8197,
	ErrorSelfServiceSiteCreateCallFailed = 8198
}
