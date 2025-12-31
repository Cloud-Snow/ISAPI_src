using System;
using System.Collections;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.UserProfiles;

internal class ProfileMasterCache
{
	private UserProfileManager m_userProfileManager;

	private OrganizationProfileManager m_organizationProfileManager;

	private Microsoft.Office.Server.UserProfiles.ProfileTreeCache m_organizationTree;

	private Microsoft.Office.Server.UserProfiles.ProfileTreeCache m_userTree;

	private Hashtable m_searchSearchCache;

	private int m_cacheVersion;

	public UserProfileManager UserProfileManager => m_userProfileManager;

	[Obsolete("This property is no longer supported.")]
	public OrganizationProfileManager OrganizationProfileManager => m_organizationProfileManager;

	public int CacheVersion
	{
		get
		{
			return m_cacheVersion;
		}
		set
		{
			m_cacheVersion = value;
		}
	}

	public Microsoft.Office.Server.UserProfiles.ProfileTreeCache UserTree
	{
		get
		{
			if (m_userTree == null)
			{
				m_userTree = new Microsoft.Office.Server.UserProfiles.ProfileTreeCache(m_userProfileManager);
			}
			return m_userTree;
		}
	}

	public Microsoft.Office.Server.UserProfiles.ProfileTreeCache OrganizationTree
	{
		get
		{
			if (m_organizationTree == null)
			{
				m_organizationTree = new Microsoft.Office.Server.UserProfiles.ProfileTreeCache(m_organizationProfileManager);
			}
			return m_organizationTree;
		}
	}

	private ProfileMasterCache(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException(StringResourceManager.GetString("Exception_ProfileMasterCache_ApplicationProxyNull"));
		}
		m_userProfileManager = new UserProfileManager(userProfileApplicationProxy, partitionID, IgnoreUserPrivacy: false);
		m_organizationProfileManager = new OrganizationProfileManager(userProfileApplicationProxy, partitionID);
		m_searchSearchCache = new Hashtable();
	}

	internal static Microsoft.Office.Server.UserProfiles.ProfileMasterCache GetProfileMasterCache(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException(StringResourceManager.GetString("Exception_ProfileMasterCache_ApplicationProxyNull"));
		}
		return userProfileApplicationProxy.GetProfileMasterCache(partitionID);
	}

	internal static Microsoft.Office.Server.UserProfiles.ProfileMasterCache GetInstanceForProxy(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		return new Microsoft.Office.Server.UserProfiles.ProfileMasterCache(userProfileApplicationProxy, partitionID);
	}

	public static Microsoft.Office.Server.UserProfiles.ProfileMasterCache GetProfileMasterCache()
	{
		return GetProfileMasterCache(SPServiceContext.Current);
	}

	public static Microsoft.Office.Server.UserProfiles.ProfileMasterCache GetProfileMasterCache(SPServiceContext context)
	{
		if (null == context)
		{
			throw new ArgumentNullException(StringResourceManager.GetString("Exception_ProfileMasterCache_ServiceContextNull"));
		}
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(context);
		Guid partitionID = rawPartitionID;
		return GetProfileMasterCache(Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(context), partitionID);
	}

	public void Clear()
	{
		UserTree.Clear();
		OrganizationTree.Clear();
	}

	public void UpdateSingleNode(ProfileBase profile)
	{
		if ((profile.ProfileType != ProfileType.User || !UserTree.DoesNodeExist(profile.RecordId) || !UserTree[profile.RecordId].Update(profile)) && profile.ProfileType == ProfileType.Organization && OrganizationTree.DoesNodeExist(profile.RecordId))
		{
			OrganizationTree[profile.RecordId].Update(profile);
		}
	}

	public Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase GetProfileTreeNodeForUser(long RecordId)
	{
		Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase profileTreeNodeBase = UserTree[RecordId];
		if (profileTreeNodeBase == null)
		{
			UserTree.Add(RecordId);
			profileTreeNodeBase = UserTree[RecordId];
		}
		return profileTreeNodeBase;
	}

	[Obsolete("This method is no longer supported.")]
	public Microsoft.Office.Server.UserProfiles.ProfileTreeNodeOrganization GetProfileTreeNodeForOrganization(long RecordId)
	{
		Microsoft.Office.Server.UserProfiles.ProfileTreeNodeOrganization profileTreeNodeOrganization = OrganizationTree[RecordId] as Microsoft.Office.Server.UserProfiles.ProfileTreeNodeOrganization;
		if (profileTreeNodeOrganization == null)
		{
			OrganizationTree.Add(RecordId);
			profileTreeNodeOrganization = OrganizationTree[RecordId] as Microsoft.Office.Server.UserProfiles.ProfileTreeNodeOrganization;
		}
		return profileTreeNodeOrganization;
	}

	public Microsoft.Office.Server.UserProfiles.ProfileTree RetrieveProfileTree(string searchPattern, ProfileSearchFlags sFlags)
	{
		Microsoft.Office.Server.UserProfiles.ProfileTree profileTree = new Microsoft.Office.Server.UserProfiles.ProfileTree(OrganizationTree);
		string[] searchPatterns = searchPattern.Split(' ');
		ProfileBase[] array = ProfileSearchManager.GetProfileSearchManager().Search(searchPatterns, sFlags);
		ProfileBase[] array2 = array;
		foreach (ProfileBase profileBase in array2)
		{
			if (profileBase.ProfileType == ProfileType.User)
			{
				UserProfile userProfile = profileBase as UserProfile;
				OrganizationProfile[] myOrganizations = userProfile.GetMyOrganizations();
				Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase profileTreeNodeForUser = GetProfileTreeNodeForUser(userProfile.RecordId);
				if (myOrganizations != null && myOrganizations.Length > 0)
				{
					OrganizationProfile[] array3 = myOrganizations;
					foreach (OrganizationProfile organizationProfile in array3)
					{
						profileTree.Add(organizationProfile.RecordId);
						Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase profileTreeNodeBase = profileTree[organizationProfile.RecordId];
						while (profileTreeNodeBase != null && profileTreeNodeBase is Microsoft.Office.Server.UserProfiles.ProfileTreeNodeOrganization profileTreeNodeOrganization)
						{
							profileTreeNodeOrganization.AddSearchResult(profileTreeNodeForUser);
							profileTreeNodeBase = profileTreeNodeBase.GetParent() as Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase;
						}
					}
				}
				else
				{
					if (profileTree[0L] == null)
					{
						profileTree.Add(0L);
					}
					(profileTree[0L] as Microsoft.Office.Server.UserProfiles.ProfileTreeNodeOrganization).AddSearchResult(profileTreeNodeForUser);
				}
			}
			else if (profileBase.ProfileType == ProfileType.Organization)
			{
				OrganizationProfile organizationProfile2 = profileBase as OrganizationProfile;
				profileTree.Add(organizationProfile2.RecordId);
				Microsoft.Office.Server.UserProfiles.ProfileTreeNodeBase profileTreeNodeForOrganization = GetProfileTreeNodeForOrganization(organizationProfile2.RecordId);
				for (Microsoft.Office.Server.UserProfiles.ProfileTreeNodeOrganization profileTreeNodeOrganization2 = profileTree[organizationProfile2.RecordId] as Microsoft.Office.Server.UserProfiles.ProfileTreeNodeOrganization; profileTreeNodeOrganization2 != null; profileTreeNodeOrganization2 = ((!(profileTreeNodeOrganization2.GetParent() is Microsoft.Office.Server.UserProfiles.ProfileTreeNodeOrganization profileTreeNodeOrganization3)) ? null : profileTreeNodeOrganization3))
				{
					profileTreeNodeOrganization2.AddSearchResult(profileTreeNodeForOrganization);
				}
			}
		}
		return profileTree;
	}

	public Microsoft.Office.Server.UserProfiles.ProfileTree RetrieveProfileTree(string searchPattern, ProfileSearchFlags sFlags, bool fRefresh)
	{
		string key = sFlags.ToString() + '_' + searchPattern;
		if (fRefresh)
		{
			m_searchSearchCache.Remove(key);
		}
		if (m_searchSearchCache.ContainsKey(key))
		{
			return m_searchSearchCache[key] as Microsoft.Office.Server.UserProfiles.ProfileTree;
		}
		return RetrieveProfileTree(searchPattern, sFlags);
	}
}
