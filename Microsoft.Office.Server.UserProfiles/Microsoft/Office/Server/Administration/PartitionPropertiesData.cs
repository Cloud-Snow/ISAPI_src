using System;

namespace Microsoft.Office.Server.Administration;

internal struct PartitionPropertiesData
{
	internal readonly Guid m_PartitionID;

	internal readonly DateTime m_LastModifiedTime;

	internal readonly string m_CanonicalMySitePortalUrl;

	internal readonly string m_PreviousMySitePortalUrl;

	internal readonly string m_CanonicalSearchCenterUrl;

	internal readonly int m_PeopleResultsScope;

	internal readonly int m_DocumentResultsScope;

	internal readonly string m_MySiteEmailSenderName;

	internal readonly string m_SecondaryMySiteOwner;

	internal readonly string m_SynchronizationOU;

	internal readonly string m_SerializedUserAcl;

	internal readonly bool m_NewsFeedEnabled;

	internal readonly bool m_MigrateO14ActivitiesEnabled;

	internal readonly bool m_MySiteMicroblogEMailsEnabled;

	internal readonly bool m_MySitesPublicEnabled;

	internal readonly bool m_AccessDelegationOnMySiteCleanupEnabled;

	internal readonly string m_LangPacksApplied;

	internal readonly string m_SecondaryMySiteAdmin;

	internal readonly bool m_SecondaryMySiteAdminEnabled;

	internal readonly int m_State;

	internal readonly long m_Id;

	internal PartitionPropertiesData(Guid partitionID, DateTime lastModifiedTime, string canonicalMySitePortalUrl, string previousMySitePortalUrl, string canonicalSearchCenterUrl, int peopleResultsScope, int documentResultsScope, string mySiteEmailSenderName, string synchronizationOU, string serializedUserAcl, string secondaryMySiteOwner, bool newsFeedEnabled, bool migrateO14ActivitiesEnabled, bool mySiteMicroblogEMailsEnabled, bool mySitesPublicEnabled, bool accessDelegationOnMySiteCleanupEnabled, string langPacksApplied, bool secondaryMySiteAdminEnabled, string secondaryMySiteAdmin, int state, long id)
	{
		m_PartitionID = partitionID;
		m_LastModifiedTime = lastModifiedTime;
		m_CanonicalMySitePortalUrl = canonicalMySitePortalUrl;
		m_PreviousMySitePortalUrl = previousMySitePortalUrl;
		m_CanonicalSearchCenterUrl = canonicalSearchCenterUrl;
		m_PeopleResultsScope = peopleResultsScope;
		m_DocumentResultsScope = documentResultsScope;
		m_MySiteEmailSenderName = mySiteEmailSenderName;
		m_SynchronizationOU = synchronizationOU;
		m_SerializedUserAcl = serializedUserAcl;
		m_SecondaryMySiteOwner = secondaryMySiteOwner;
		m_NewsFeedEnabled = newsFeedEnabled;
		m_MigrateO14ActivitiesEnabled = migrateO14ActivitiesEnabled;
		m_MySiteMicroblogEMailsEnabled = mySiteMicroblogEMailsEnabled;
		m_MySitesPublicEnabled = mySitesPublicEnabled;
		m_AccessDelegationOnMySiteCleanupEnabled = accessDelegationOnMySiteCleanupEnabled;
		if (!string.IsNullOrEmpty(langPacksApplied))
		{
			m_LangPacksApplied = string.Intern(langPacksApplied);
		}
		else
		{
			m_LangPacksApplied = langPacksApplied;
		}
		m_SecondaryMySiteAdminEnabled = secondaryMySiteAdminEnabled;
		m_SecondaryMySiteAdmin = secondaryMySiteAdmin;
		m_State = state;
		m_Id = id;
	}
}
