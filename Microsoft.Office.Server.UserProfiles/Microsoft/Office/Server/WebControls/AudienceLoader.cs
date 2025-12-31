using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using System.Web;
using Microsoft.Office.Server.Audience;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.WebControls;

/// <summary>Gets the current user's audience information and caches it so the audience information does not need to be loaded again.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class AudienceLoader
{
	private AudienceManager audienceManager;

	private Hashtable globalAudienceHash;

	private Hashtable dlHash;

	private Hashtable sharePointGroupHash;

	private ArrayList userAudienceIDs;

	private bool hasFetchedUserAudiences;

	private bool hasFetchedUserMemberships;

	private bool hasFetchedUserSharePointGroups;

	internal SortedDictionary<Guid, bool> m_htAudiences = new SortedDictionary<Guid, bool>();

	internal SortedDictionary<string, bool> m_htDistributionLists = new SortedDictionary<string, bool>(StringComparer.OrdinalIgnoreCase);

	internal SortedDictionary<string, bool> m_htSharepointGroups = new SortedDictionary<string, bool>(StringComparer.OrdinalIgnoreCase);

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.WebControls.AudienceLoader" /> class.</summary>
	public AudienceLoader()
	{
	}

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.Audience.AudienceManager" /> for managing the user's audience information.</summary>
	/// <returns>The <see cref="T:Microsoft.Office.Server.Audience.AudienceManager" /> object that represents the entry point for the audience classes.</returns>
	public AudienceManager GetAudienceManager()
	{
		if (audienceManager == null)
		{
			audienceManager = new AudienceManager(SPServiceContext.Current);
		}
		return audienceManager;
	}

	/// <summary>Returns the current user's audience IDs or names from the cache.</summary>
	/// <returns>The <see cref="T:System.Collections.ArrayList" /> object that contains the current user's audience IDs or names.</returns>
	/// <param name="needAudienceName">The <see cref="T:System.Boolean" /> object that specifies whether audience name or ID should be retrieved in the array.</param>
	public ArrayList GetUserAudienceIDs(bool needAudienceName)
	{
		EnsureCurrentUserAudienceIDs(needAudienceName, loadAudiences: true, loadMemberships: true, loadSharePointGroups: true);
		return userAudienceIDs;
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly.</summary>
	/// <param name="needAudienceName"></param>
	public void EnsureCurrentUserAudienceIDs(bool needAudienceName)
	{
		GetUserAudienceIDs(needAudienceName);
	}

	internal void EnsureCurrentUserAudienceIDs(bool needAudienceName, bool loadAudiences, bool loadMemberships, bool loadSharePointGroups)
	{
		if ((loadAudiences && !hasFetchedUserAudiences) || (loadMemberships && !hasFetchedUserMemberships) || (loadSharePointGroups && !hasFetchedUserSharePointGroups))
		{
			loadAudiences = loadAudiences && !hasFetchedUserAudiences;
			loadSharePointGroups = loadSharePointGroups && !hasFetchedUserSharePointGroups;
			loadMemberships = loadMemberships && !hasFetchedUserMemberships;
			AudienceManager audienceManager = GetAudienceManager();
			ArrayList c = audienceManager.GetUserAudienceIDs(null, null, loadAudiences, loadSharePointGroups, loadMemberships);
			if (userAudienceIDs == null)
			{
				userAudienceIDs = c;
			}
			else
			{
				userAudienceIDs.AddRange(c);
			}
			hasFetchedUserAudiences |= loadAudiences;
			hasFetchedUserMemberships |= loadMemberships;
			hasFetchedUserSharePointGroups |= loadSharePointGroups;
			UpdateAudienceRunTimeCheckHashs(loadAudiences, loadMemberships, loadSharePointGroups);
		}
	}

	/// <summary>Determines whether the current user is a member of the specified global audience.</summary>
	/// <returns>true if the current user is a member of the specified global audience; otherwise, false.</returns>
	/// <param name="guid">The <see cref="T:System.String" /> object represents the ID of the global audience and is used to check whether the current user is a member. </param>
	public bool IsUserMemberOfGlobalAudience(string guid)
	{
		if (string.IsNullOrEmpty(guid))
		{
			return false;
		}
		EnsureCurrentUserAudienceIDs(needAudienceName: false, loadAudiences: true, loadMemberships: false, loadSharePointGroups: false);
		return globalAudienceHash.ContainsKey(guid.ToString());
	}

	/// <summary>Determines whether the current user is a member of the specified SharePoint group.</summary>
	/// <returns>true if the current user is a member of the specified SharePoint group; otherwise, false.</returns>
	/// <param name="groupDisplayName">The <see cref="T:System.String" /> object represents the display name of the SharePoint group.</param>
	public bool IsUserMemberOfSharePointGroup(string groupDisplayName)
	{
		EnsureCurrentUserAudienceIDs(needAudienceName: false, loadAudiences: false, loadMemberships: false, loadSharePointGroups: true);
		return sharePointGroupHash.ContainsKey(groupDisplayName);
	}

	/// <summary>Determines whether the current user is a member of the specified distribution list.</summary>
	/// <returns>true if the current user is a member of the specified distribution list; otherwise, false.</returns>
	/// <param name="dlDistringuishedName">The <see cref="T:System.String" /> object represents the name of the distribution list.</param>
	public bool IsUserMemberOfDL(string dlDistringuishedName)
	{
		EnsureCurrentUserAudienceIDs(needAudienceName: false, loadAudiences: false, loadMemberships: true, loadSharePointGroups: false);
		return dlHash.ContainsKey(dlDistringuishedName);
	}

	private void UpdateAudienceRunTimeCheckHashs(bool loadAudiences, bool loadMemberships, bool loadSharePointGroups)
	{
		ConvertUserAudienceIdListToDictionary(userAudienceIDs, loadAudiences, loadMemberships, loadSharePointGroups, ref globalAudienceHash, ref dlHash, ref sharePointGroupHash);
	}

	internal static void ConvertUserAudienceIdListToDictionary(ArrayList audienceIDs, ref Hashtable newAudienceHash, ref Hashtable newDlHash, ref Hashtable newSharePointGroupHash)
	{
		ConvertUserAudienceIdListToDictionary(audienceIDs, loadAudiences: true, loadMemberships: true, loadSharePointGroups: true, ref newAudienceHash, ref newDlHash, ref newSharePointGroupHash);
	}

	internal static void ConvertUserAudienceIdListToDictionary(ArrayList audienceIDs, bool loadAudiences, bool loadMemberships, bool loadSharePointGroups, ref Hashtable newAudienceHash, ref Hashtable newDlHash, ref Hashtable newSharePointGroupHash)
	{
		if (loadAudiences)
		{
			newAudienceHash = new Hashtable(StringComparer.Create(CultureInfo.InvariantCulture, ignoreCase: true));
		}
		if (loadMemberships)
		{
			newDlHash = new Hashtable(StringComparer.Create(CultureInfo.InvariantCulture, ignoreCase: true));
		}
		if (loadSharePointGroups)
		{
			newSharePointGroupHash = new Hashtable(StringComparer.Create(CultureInfo.InvariantCulture, ignoreCase: true));
		}
		if (audienceIDs == null)
		{
			return;
		}
		foreach (AudienceNameID audienceID in audienceIDs)
		{
			switch (audienceID.AudienceType)
			{
			case AudienceType.Global:
				if (loadAudiences)
				{
					newAudienceHash.Add(audienceID.AudienceID, audienceID);
				}
				break;
			case AudienceType.DL:
				if (loadMemberships)
				{
					newDlHash.Add(audienceID.DLDistinguishedName, audienceID);
				}
				break;
			case AudienceType.SharePointGroup:
				if (loadSharePointGroups)
				{
					newSharePointGroupHash.Add(audienceID.SharePointGroupName, audienceID);
				}
				break;
			default:
				throw new AudienceException(string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString("AudienceInvalidAudienceTypeError"), new object[1] { audienceID.AudienceType }));
			}
		}
	}

	internal static void GetAudiencesFetchedDuringPageRequest(out SortedDictionary<Guid, bool> audiences, out SortedDictionary<string, bool> distributionLists, out SortedDictionary<string, bool> siteGroups)
	{
		if (HttpContext.Current == null)
		{
			throw new InvalidOperationException(StringResourceManager.GetString("Exception_AudienceLoader_cs0"));
		}
		AudienceLoader audienceLoader = GetAudienceLoader();
		audiences = audienceLoader.m_htAudiences;
		distributionLists = audienceLoader.m_htDistributionLists;
		siteGroups = audienceLoader.m_htSharepointGroups;
	}

	internal static void RegisterAudienceFetchedDuringPageRequest(Guid audienceId, bool isMember)
	{
		if (HttpContext.Current != null)
		{
			AudienceLoader audienceLoader = GetAudienceLoader();
			if (!audienceLoader.m_htAudiences.ContainsKey(audienceId) || !audienceLoader.m_htAudiences[audienceId])
			{
				audienceLoader.m_htAudiences[audienceId] = isMember;
			}
		}
	}

	internal static void RegisterAudienceFetchedDuringPageRequest(string distributionListId, bool isMember)
	{
		if (HttpContext.Current != null)
		{
			AudienceLoader audienceLoader = GetAudienceLoader();
			if (!audienceLoader.m_htDistributionLists.ContainsKey(distributionListId) || !audienceLoader.m_htDistributionLists[distributionListId])
			{
				audienceLoader.m_htDistributionLists[distributionListId] = isMember;
			}
		}
	}

	internal static void RegisterSharePointGroupFetchedDuringPageRequest(string siteGroupId, bool isMember)
	{
		if (HttpContext.Current != null)
		{
			AudienceLoader audienceLoader = GetAudienceLoader();
			if (!audienceLoader.m_htSharepointGroups.ContainsKey(siteGroupId) || !audienceLoader.m_htSharepointGroups[siteGroupId])
			{
				audienceLoader.m_htSharepointGroups[siteGroupId] = isMember;
			}
		}
	}

	/// <summary>Returns the current user's audience information from the cache.</summary>
	/// <returns>The <see cref="T:Microsoft.Office.Server.WebControls.AudienceLoader" /> object that represents the current user's audience information from the cache.</returns>
	public static AudienceLoader GetAudienceLoader()
	{
		AudienceLoader audienceLoader = null;
		audienceLoader = (AudienceLoader)HttpContext.Current.Items["__SPS_AudienceLoader_Audiences"];
		if (audienceLoader == null)
		{
			audienceLoader = new AudienceLoader();
			HttpContext.Current.Items["__SPS_AudienceLoader_Audiences"] = audienceLoader;
		}
		return audienceLoader;
	}
}
