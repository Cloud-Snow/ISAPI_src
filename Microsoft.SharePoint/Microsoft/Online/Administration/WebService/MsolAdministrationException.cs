using System;
using System.CodeDom.Compiler;
using System.Diagnostics;
using System.Runtime.Serialization;

namespace Microsoft.Online.Administration.WebService;

[DataContract(Name = "MsolAdministrationException", Namespace = "http://schemas.datacontract.org/2004/07/Microsoft.Online.Administration.WebService")]
[DebuggerStepThrough]
[GeneratedCode("System.Runtime.Serialization", "3.0.0.0")]
[KnownType(typeof(AccessDeniedException))]
[KnownType(typeof(BindingRedirectionException))]
[KnownType(typeof(CannotDemotePartnerWithActivePartnershipsException))]
[KnownType(typeof(CompanyNotFoundException))]
[KnownType(typeof(CompanyTypeNotSupportedException))]
[KnownType(typeof(ContactNotFoundException))]
[KnownType(typeof(ContractAlreadyExistsException))]
[KnownType(typeof(ContractNotFoundException))]
[KnownType(typeof(DataOperationException))]
[KnownType(typeof(DefaultDomainDeletionException))]
[KnownType(typeof(DefaultDomainInvalidAuthenticationException))]
[KnownType(typeof(DefaultDomainUnsetException))]
[KnownType(typeof(DirSyncStatusChangeNotAllowedException))]
[KnownType(typeof(DirectoryInternalServiceException))]
[KnownType(typeof(DomainAlreadyExistsException))]
[KnownType(typeof(DomainAlreadyExistsInOldSystemException))]
[KnownType(typeof(DomainCapabilitySetException))]
[KnownType(typeof(DomainCapabilityUnavailableException))]
[KnownType(typeof(DomainCapabilityUnsetException))]
[KnownType(typeof(DomainDataOperationException))]
[KnownType(typeof(DomainHasChildDomainException))]
[KnownType(typeof(DomainLiveNamespaceAuthenticationException))]
[KnownType(typeof(DomainLiveNamespaceExistsException))]
[KnownType(typeof(DomainLiveNamespaceUnmanagedException))]
[KnownType(typeof(DomainLiveNamespaceUriConflictException))]
[KnownType(typeof(DomainNameConflictException))]
[KnownType(typeof(DomainNameForbiddenWordException))]
[KnownType(typeof(DomainNotEmptyException))]
[KnownType(typeof(DomainNotFoundException))]
[KnownType(typeof(DomainNotRootException))]
[KnownType(typeof(DomainOverlappingOperationException))]
[KnownType(typeof(DomainPendingDeletionException))]
[KnownType(typeof(DomainUnexpectedAuthenticationException))]
[KnownType(typeof(DomainVerificationMissingCnameException))]
[KnownType(typeof(DomainVerificationMissingDnsRecordException))]
[KnownType(typeof(DomainVerificationWrongCnameTargetException))]
[KnownType(typeof(GroupAlreadyExistsException))]
[KnownType(typeof(GroupDeletionNotAllowedException))]
[KnownType(typeof(GroupMemberNotFoundException))]
[KnownType(typeof(GroupNotFoundException))]
[KnownType(typeof(GroupUpdateNotAllowedException))]
[KnownType(typeof(IdentityInternalServiceException))]
[KnownType(typeof(IncorrectPasswordException))]
[KnownType(typeof(InitialDomainDeletionException))]
[KnownType(typeof(InitialDomainUpdateException))]
[KnownType(typeof(InternalServiceException))]
[KnownType(typeof(InvalidContextException))]
[KnownType(typeof(InvalidHeaderException))]
[KnownType(typeof(InvalidLicenseConfigurationException))]
[KnownType(typeof(InvalidListContextException))]
[KnownType(typeof(InvalidParameterException))]
[KnownType(typeof(InvalidPasswordContainMemberNameException))]
[KnownType(typeof(InvalidPasswordException))]
[KnownType(typeof(InvalidPasswordWeakException))]
[KnownType(typeof(InvalidServicePlanException))]
[KnownType(typeof(InvalidSubscriptionStatusException))]
[KnownType(typeof(InvalidUserLicenseException))]
[KnownType(typeof(InvalidUserLicenseOptionException))]
[KnownType(typeof(ItemCountValidationException))]
[KnownType(typeof(LicenseQuotaExceededException))]
[KnownType(typeof(MailEnabledGroupsNotSupportedException))]
[KnownType(typeof(MemberAlreadyExistsException))]
[KnownType(typeof(ObjectAlreadyExistsException))]
[KnownType(typeof(ObjectNotFoundException))]
[KnownType(typeof(PageNotAvailableException))]
[KnownType(typeof(PartnerNotDapEnabledException))]
[KnownType(typeof(PartnerNotFoundException))]
[KnownType(typeof(PropertyDomainValidationException))]
[KnownType(typeof(PropertyNotSettableException))]
[KnownType(typeof(PropertyValidationException))]
[KnownType(typeof(QuotaExceededException))]
[KnownType(typeof(RemoveDirSyncObjectNotAllowedException))]
[KnownType(typeof(RemoveSelfFromRoleException))]
[KnownType(typeof(RequiredPropertyNotSetException))]
[KnownType(typeof(RestoreUserErrorException))]
[KnownType(typeof(RestoreUserLicenseErrorException))]
[KnownType(typeof(RestoreUserNotAllowedException))]
[KnownType(typeof(RoleMemberNotFoundException))]
[KnownType(typeof(RoleNotFoundException))]
[KnownType(typeof(ServiceIsNotOfferedException))]
[KnownType(typeof(ServiceNotProvisionedException))]
[KnownType(typeof(ServicePrincipalCredentialNotSettableException))]
[KnownType(typeof(ServicePrincipalNotFoundException))]
[KnownType(typeof(ServiceUnavailableException))]
[KnownType(typeof(SetUnverifiedDomainAsDefaultException))]
[KnownType(typeof(StringLengthValidationException))]
[KnownType(typeof(StringSyntaxValidationException))]
[KnownType(typeof(SubscriptionNotFoundException))]
[KnownType(typeof(TenantNotPartnerTypeException))]
[KnownType(typeof(TooManySearchResultsException))]
[KnownType(typeof(TooManyUnverifiedDomainException))]
[KnownType(typeof(TooManyUserViewsException))]
[KnownType(typeof(UniquenessValidationException))]
[KnownType(typeof(UserAccountDisabledException))]
[KnownType(typeof(UserAlreadyExistsException))]
[KnownType(typeof(UserAuthenticationUnchangedException))]
[KnownType(typeof(UserConflictAuthenticationException))]
[KnownType(typeof(UserNotFoundException))]
[KnownType(typeof(UserRemoveSelfException))]
[KnownType(typeof(UserViewNotFoundException))]
[KnownType(typeof(UserViewReadOnlyException))]
internal class MsolAdministrationException : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataField;

	private string HelpLinkField;

	private string MessageField;

	private Guid? OperationIdField;

	private string SourceField;

	private string StackTraceField;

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
	internal string HelpLink
	{
		get
		{
			return HelpLinkField;
		}
		set
		{
			HelpLinkField = value;
		}
	}

	[DataMember]
	internal string Message
	{
		get
		{
			return MessageField;
		}
		set
		{
			MessageField = value;
		}
	}

	[DataMember]
	internal Guid? OperationId
	{
		get
		{
			return OperationIdField;
		}
		set
		{
			OperationIdField = value;
		}
	}

	[DataMember]
	internal string Source
	{
		get
		{
			return SourceField;
		}
		set
		{
			SourceField = value;
		}
	}

	[DataMember]
	internal string StackTrace
	{
		get
		{
			return StackTraceField;
		}
		set
		{
			StackTraceField = value;
		}
	}
}
