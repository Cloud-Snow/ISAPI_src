using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "Response", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
[KnownType(typeof(ActivateUserResponse))]
[KnownType(typeof(AddDomainResponse))]
[KnownType(typeof(AddGroupResponse))]
[KnownType(typeof(AddServicePrincipalResponse))]
[KnownType(typeof(AddUser2Response))]
[KnownType(typeof(AddUserResponse))]
[KnownType(typeof(AddVerifiedDomainResponse))]
[KnownType(typeof(ChangeUserPrincipalNameByUpnResponse))]
[KnownType(typeof(ChangeUserPrincipalNameResponse))]
[KnownType(typeof(CheckAccessForTenantResponse))]
[KnownType(typeof(CheckAccessResponse))]
[KnownType(typeof(CheckLicensesResponse))]
[KnownType(typeof(ConvertFederatedUserToManagedResponse))]
[KnownType(typeof(GetApplicationDataResponse))]
[KnownType(typeof(GetClientConfigurationParametersResponse))]
[KnownType(typeof(GetCompanyInformationResponse))]
[KnownType(typeof(GetConfigurationSettingsResponse))]
[KnownType(typeof(GetContactErrorsResponse))]
[KnownType(typeof(GetContactResponse))]
[KnownType(typeof(GetDomainCapabilityDnsResponse))]
[KnownType(typeof(GetDomainFederationSettingsResponse))]
[KnownType(typeof(GetDomainResponse))]
[KnownType(typeof(GetDomainVerificationDnsResponse))]
[KnownType(typeof(GetGroupErrorsResponse))]
[KnownType(typeof(GetGroupResponse))]
[KnownType(typeof(GetHeaderInfoResponse))]
[KnownType(typeof(GetPartnerInformationResponse))]
[KnownType(typeof(GetRoleByNameResponse))]
[KnownType(typeof(GetRoleResponse))]
[KnownType(typeof(GetServicePrincipalByAppPrincipalIdResponse))]
[KnownType(typeof(GetServicePrincipalBySpnResponse))]
[KnownType(typeof(GetServicePrincipalResponse))]
[KnownType(typeof(GetSubscriptionResponse))]
[KnownType(typeof(GetUsageLocationsResponse))]
[KnownType(typeof(GetUserByLiveIdResponse))]
[KnownType(typeof(GetUserByUpnResponse))]
[KnownType(typeof(GetUserErrorsResponse))]
[KnownType(typeof(GetUserLicensesByUpnResponse))]
[KnownType(typeof(GetUserLicensesResponse))]
[KnownType(typeof(GetUserPhotoResponse))]
[KnownType(typeof(GetUserResponse))]
[KnownType(typeof(GetUserViewByNameResponse))]
[KnownType(typeof(GetUserViewResponse))]
[KnownType(typeof(ListAccountSkusResponse))]
[KnownType(typeof(ListContactReferencesResponse))]
[KnownType(typeof(ListContactsResponse))]
[KnownType(typeof(ListDomainsResponse))]
[KnownType(typeof(ListGroupMembersResponse))]
[KnownType(typeof(ListGroupReferencesResponse))]
[KnownType(typeof(ListGroupsResponse))]
[KnownType(typeof(ListPartnerContractsResponse))]
[KnownType(typeof(ListPartnersResponse))]
[KnownType(typeof(ListRoleMembersResponse))]
[KnownType(typeof(ListRolesForUserByUpnResponse))]
[KnownType(typeof(ListRolesForUserResponse))]
[KnownType(typeof(ListRolesResponse))]
[KnownType(typeof(ListServicePrincipalCredentialsByAppPrincipalIdResponse))]
[KnownType(typeof(ListServicePrincipalCredentialsBySpnResponse))]
[KnownType(typeof(ListServicePrincipalCredentialsResponse))]
[KnownType(typeof(ListServicePrincipalsResponse))]
[KnownType(typeof(ListSubscriptionsResponse))]
[KnownType(typeof(ListTasksForCurrentUser2Response))]
[KnownType(typeof(ListTasksForCurrentUserResponse))]
[KnownType(typeof(ListUserReferencesResponse))]
[KnownType(typeof(ListUserViewsResponse))]
[KnownType(typeof(ListUsersResponse))]
[KnownType(typeof(LoginUserResponse))]
[KnownType(typeof(NavigateContactReferenceResultsResponse))]
[KnownType(typeof(NavigateContactResultsResponse))]
[KnownType(typeof(NavigateGroupMemberResultsResponse))]
[KnownType(typeof(NavigateGroupReferenceResultsResponse))]
[KnownType(typeof(NavigateGroupResultsResponse))]
[KnownType(typeof(NavigatePartnerContractsResponse))]
[KnownType(typeof(NavigateRoleMemberResultsResponse))]
[KnownType(typeof(NavigateServicePrincipalResultsResponse))]
[KnownType(typeof(NavigateUserReferenceResultsResponse))]
[KnownType(typeof(NavigateUserResultsResponse))]
[KnownType(typeof(ResetUserPasswordByUpnResponse))]
[KnownType(typeof(ResetUserPasswordResponse))]
[KnownType(typeof(RestoreUserByUpnResponse))]
[KnownType(typeof(RestoreUserResponse))]
[KnownType(typeof(TestConnectionResponse))]
[KnownType(typeof(VerifyDomainCapabilityResponse))]
internal class Response : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	public ExtensionDataObject ExtensionData
	{
		get
		{
			return extensionDataField;
		}
		set
		{
			extensionDataField = value;
		}
	}
}
