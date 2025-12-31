using System;
using System.Collections.Generic;
using System.Runtime.Serialization;
using System.Security.Principal;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;

namespace Microsoft.Office.Server.UserProfiles;

[DataContract(Name = "ProfilePropertyData", Namespace = "http://Microsoft/Office/Server/UserProfiles")]
internal class ProfilePropertyData
{
	[DataMember]
	internal string ProfileDatabaseConnectionString { get; set; }

	[DataMember]
	internal string SocialDatabaseConnectionString { get; set; }

	[DataMember]
	internal int ProfileStoreCollationId { get; set; }

	[DataMember]
	internal int ProfileStoreLanguage { get; set; }

	[DataMember]
	internal string ILMMachineName { get; set; }

	[DataMember]
	internal bool UseOnlyPreferredDomainControllers { get; set; }

	[DataMember]
	internal bool IsIlmFullyConfigured { get; set; }

	[DataMember]
	internal string ChangeJobSchedule { get; set; }

	[DataMember]
	internal bool IsSynchronizationRunning { get; set; }

	[DataMember]
	internal SPPartitionOptions PartitionOptions { get; set; }

	[DataMember]
	internal string ProfileDatabaseSchemaVersion { get; set; }

	[DataMember]
	internal string ProfileDatabaseBackwardsCompatibleSchemaVersion { get; set; }

	[DataMember]
	internal string SocialDatabaseSchemaVersion { get; set; }

	[DataMember]
	internal string SocialDatabaseBackwardsCompatibleSchemaVersion { get; set; }

	[DataMember]
	internal string SerializedAdministratorAcl { get; set; }

	[DataMember]
	internal bool? IsClaimProvider { get; set; }

	[DataMember]
	internal bool IgnoreIsActiveFlag { get; set; }

	[DataMember]
	internal bool IsInitialDataPopulated { get; set; }

	[DataMember]
	internal int PerfmonInstanceHandle { get; set; }

	[DataMember]
	internal Guid AppID { get; set; }

	[DataMember]
	internal SPObjectStatus AppStatus { get; set; }

	[DataMember]
	internal List<Guid> PartitionIDs { get; set; }

	[DataMember]
	internal bool IsUpscaleILMUsed { get; set; }

	[DataMember]
	internal bool NoILMUsed { get; set; }

	[DataMember]
	internal bool IsUsersOnlyILMImport { get; set; }

	[DataMember]
	internal bool IsCrossForestADImport { get; set; }

	[DataMember]
	internal bool SkipBDCImport { get; set; }

	[DataMember]
	internal bool NetBIOSDomainNamesEnabled { get; set; }

	[DataMember]
	internal Guid SyncServiceInstanceId { get; set; }

	[DataMember]
	internal int FeedCacheTTLHours { get; set; }

	[DataMember]
	internal int FeedCacheLMTTTLDeltaHours { get; set; }

	[DataMember]
	internal Guid Secret { get; set; }

	[DataMember]
	internal int DaysWorthOfEventsToKeep { get; set; }

	[DataMember]
	internal int FeedCacheMaxPostLength { get; set; }

	[DataMember]
	internal int FeedCacheMaxPostMentions { get; set; }

	[DataMember]
	internal int FeedCacheMaxPostTags { get; set; }

	[DataMember]
	internal bool FeedCacheRefPostsAsync { get; set; }

	[DataMember]
	internal int FeedCacheSPRequestsPerMention { get; set; }

	[DataMember]
	internal int FeedCacheLookupTimeoutMs { get; set; }

	[DataMember]
	internal int PeopleFollowingLimit { get; set; }

	[DataMember]
	internal int DocumentsFollowingLimit { get; set; }

	[DataMember]
	internal int SitesFollowingLimit { get; set; }

	[DataMember]
	internal bool DisableAddCommentWebService { get; set; }

	[DataMember]
	internal bool DisableProfileCreationWebServicesForTenants { get; set; }

	[DataMember]
	internal int SecTrimCacheMaxTTLMinutes { get; set; }

	[DataMember]
	internal int SecTrimCacheNonAuthoritativeAccessTTLMinutes { get; set; }

	[DataMember]
	internal int SecTrimCacheThrottledTTLMinutes { get; set; }

	[DataMember]
	internal int SecTrimCacheMaxRetryCount { get; set; }

	[DataMember]
	internal int SecTrimCacheMaxNumberOfDataItems { get; set; }

	[DataMember]
	internal bool SecTrimCacheEnabled { get; set; }

	[DataMember]
	internal bool SecTrimOptimizationsEnabled { get; set; }

	[DataMember]
	internal int SecTrimMaxNumberOfSocialUrls { get; set; }

	[DataMember]
	internal Microsoft.Office.Server.Administration.UserProfileApplication.PersonalSitePagesRemoteStatus RemotePersonalSitePages { get; set; }

	[DataMember(Order = 2)]
	internal bool DisableProfilePictureMigration { get; set; }

	[DataMember(Order = 3)]
	internal bool UpaSchemaEnabled { get; set; }

	[DataMember]
	internal bool YammerEnabled { get; set; }

	internal SPAcl<Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights> AdministratorAcl { get; set; }

	internal void SetAdministratorAcl()
	{
		SPAclFormatter sPAclFormatter = new SPAclFormatter();
		SPAcl<Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights> sPAcl = sPAclFormatter.Deserialize<Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights>(SerializedAdministratorAcl);
		AddSharePointSystemRights(sPAcl);
		AdministratorAcl = sPAcl;
	}

	private static void AddSharePointSystemRights(SPAcl<Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights> acl)
	{
		SecurityIdentifier securityIdentifier = new SecurityIdentifier(WellKnownSidType.NullSid, null);
		byte[] array = new byte[securityIdentifier.BinaryLength];
		securityIdentifier.GetBinaryForm(array, 0);
		acl.Add(string.Empty, string.Empty, SPIdentifierType.SecurityIdentifier, array, Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.ManageProfiles, Microsoft.Office.Server.Administration.UserProfileApplicationAdminRights.None);
	}
}
