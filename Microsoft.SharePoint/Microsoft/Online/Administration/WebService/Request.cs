using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "Request", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
[KnownType(typeof(ActivateUserRequest))]
[KnownType(typeof(AddDomainRequest))]
[KnownType(typeof(AddGroupMembersRequest))]
[KnownType(typeof(AddGroupRequest))]
[KnownType(typeof(AddPartnerRequest))]
[KnownType(typeof(AddRoleMembersByRoleNameRequest))]
[KnownType(typeof(AddRoleMembersRequest))]
[KnownType(typeof(AddServicePrincipalCredentialsByAppPrincipalIdRequest))]
[KnownType(typeof(AddServicePrincipalCredentialsBySpnRequest))]
[KnownType(typeof(AddServicePrincipalCredentialsRequest))]
[KnownType(typeof(AddServicePrincipalRequest))]
[KnownType(typeof(AddUser2Request))]
[KnownType(typeof(AddUserRequest))]
[KnownType(typeof(AddUserViewRequest))]
[KnownType(typeof(AddUserWithRoleRequest))]
[KnownType(typeof(AddVerifiedDomainRequest))]
[KnownType(typeof(ChangeUserPrincipalNameByUpnRequest))]
[KnownType(typeof(ChangeUserPrincipalNameRequest))]
[KnownType(typeof(CheckAccessForTenantRequest))]
[KnownType(typeof(CheckAccessRequest))]
[KnownType(typeof(CheckLicensesRequest))]
[KnownType(typeof(ConvertFederatedUserToManagedRequest))]
[KnownType(typeof(GetApplicationDataRequest))]
[KnownType(typeof(GetConfigurationSettingsRequest))]
[KnownType(typeof(GetContactErrorsRequest))]
[KnownType(typeof(GetContactRequest))]
[KnownType(typeof(GetDomainCapabilityDnsRequest))]
[KnownType(typeof(GetDomainFederationSettingsRequest))]
[KnownType(typeof(GetDomainRequest))]
[KnownType(typeof(GetDomainVerificationDnsRequest))]
[KnownType(typeof(GetGroupErrorsRequest))]
[KnownType(typeof(GetGroupRequest))]
[KnownType(typeof(GetRoleByNameRequest))]
[KnownType(typeof(GetRoleRequest))]
[KnownType(typeof(GetServicePrincipalByAppPrincipalIdRequest))]
[KnownType(typeof(GetServicePrincipalBySpnRequest))]
[KnownType(typeof(GetServicePrincipalRequest))]
[KnownType(typeof(GetSubscriptionRequest))]
[KnownType(typeof(GetUsageLocationsRequest))]
[KnownType(typeof(GetUserByLiveIdRequest))]
[KnownType(typeof(GetUserByUpnRequest))]
[KnownType(typeof(GetUserErrorsRequest))]
[KnownType(typeof(GetUserLicensesByUpnRequest))]
[KnownType(typeof(GetUserLicensesRequest))]
[KnownType(typeof(GetUserPhotoRequest))]
[KnownType(typeof(GetUserRequest))]
[KnownType(typeof(GetUserViewByNameRequest))]
[KnownType(typeof(GetUserViewRequest))]
[KnownType(typeof(ListAccountSkusRequest))]
[KnownType(typeof(ListContactReferencesRequest))]
[KnownType(typeof(ListContactsRequest))]
[KnownType(typeof(ListDomainsRequest))]
[KnownType(typeof(ListGroupMembersRequest))]
[KnownType(typeof(ListGroupReferencesRequest))]
[KnownType(typeof(ListGroupsRequest))]
[KnownType(typeof(ListPartnerContractsRequest))]
[KnownType(typeof(ListRoleMembersRequest))]
[KnownType(typeof(ListRolesForUserByUpnRequest))]
[KnownType(typeof(ListRolesForUserRequest))]
[KnownType(typeof(ListServicePrincipalCredentialsByAppPrincipalIdRequest))]
[KnownType(typeof(ListServicePrincipalCredentialsBySpnRequest))]
[KnownType(typeof(ListServicePrincipalCredentialsRequest))]
[KnownType(typeof(ListServicePrincipalsRequest))]
[KnownType(typeof(ListUserReferencesRequest))]
[KnownType(typeof(ListUsersRequest))]
[KnownType(typeof(LoginUserRequest))]
[KnownType(typeof(NavigateContactReferenceResultsRequest))]
[KnownType(typeof(NavigateContactResultsRequest))]
[KnownType(typeof(NavigateGroupMemberResultsRequest))]
[KnownType(typeof(NavigateGroupReferenceResultsRequest))]
[KnownType(typeof(NavigateGroupResultsRequest))]
[KnownType(typeof(NavigatePartnerContractsRequest))]
[KnownType(typeof(NavigateRoleMemberResultsRequest))]
[KnownType(typeof(NavigateServicePrincipalResultsRequest))]
[KnownType(typeof(NavigateUserReferenceResultsRequest))]
[KnownType(typeof(NavigateUserResultsRequest))]
[KnownType(typeof(PromoteTenantRequest))]
[KnownType(typeof(RemoveContactRequest))]
[KnownType(typeof(RemoveDomainRequest))]
[KnownType(typeof(RemoveGroupMembersRequest))]
[KnownType(typeof(RemoveGroupRequest))]
[KnownType(typeof(RemovePartnerRequest))]
[KnownType(typeof(RemoveRoleMembersByRoleNameRequest))]
[KnownType(typeof(RemoveRoleMembersRequest))]
[KnownType(typeof(RemoveServicePrincipalByAppPrincipalIdRequest))]
[KnownType(typeof(RemoveServicePrincipalBySpnRequest))]
[KnownType(typeof(RemoveServicePrincipalCredentialsByAppPrincipalIdRequest))]
[KnownType(typeof(RemoveServicePrincipalCredentialsBySpnRequest))]
[KnownType(typeof(RemoveServicePrincipalCredentialsRequest))]
[KnownType(typeof(RemoveServicePrincipalRequest))]
[KnownType(typeof(RemoveUserByUpnRequest))]
[KnownType(typeof(RemoveUserRequest))]
[KnownType(typeof(RemoveUserViewByNameRequest))]
[KnownType(typeof(RemoveUserViewRequest))]
[KnownType(typeof(ResetUserPasswordByUpnRequest))]
[KnownType(typeof(ResetUserPasswordRequest))]
[KnownType(typeof(RestoreUserByUpnRequest))]
[KnownType(typeof(RestoreUserRequest))]
[KnownType(typeof(RetryContactProvisioningRequest))]
[KnownType(typeof(RetryGroupProvisioningRequest))]
[KnownType(typeof(RetryUserProvisioningRequest))]
[KnownType(typeof(SetApplicationDataRequest))]
[KnownType(typeof(SetCompanyContactInformationRequest))]
[KnownType(typeof(SetCompanyDirSyncEnabledRequest))]
[KnownType(typeof(SetCompanySettingsRequest))]
[KnownType(typeof(SetDomainAuthenticationRequest))]
[KnownType(typeof(SetDomainFederationSettingsRequest))]
[KnownType(typeof(SetDomainRequest))]
[KnownType(typeof(SetGroupRequest))]
[KnownType(typeof(SetPartnerDapEnabledRequest))]
[KnownType(typeof(SetPartnerInformationRequest))]
[KnownType(typeof(SetServicePrincipalRequest))]
[KnownType(typeof(SetUserLicensePropertiesRequest))]
[KnownType(typeof(SetUserLicensesByUpnRequest))]
[KnownType(typeof(SetUserLicensesRequest))]
[KnownType(typeof(SetUserPhotoRequest))]
[KnownType(typeof(SetUserPreferencesRequest))]
[KnownType(typeof(SetUserRequest))]
[KnownType(typeof(SetUserViewRequest))]
[KnownType(typeof(VerifyDomainCapabilityRequest))]
[KnownType(typeof(VerifyDomainRequest))]
internal class Request : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private Version BecVersionField;

	private Guid? TenantIdField;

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

	[DataMember]
	internal Version BecVersion
	{
		get
		{
			return BecVersionField;
		}
		set
		{
			BecVersionField = value;
		}
	}

	[DataMember]
	internal Guid? TenantId
	{
		get
		{
			return TenantIdField;
		}
		set
		{
			TenantIdField = value;
		}
	}
}
