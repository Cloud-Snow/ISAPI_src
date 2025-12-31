using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Audience;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Manages and executes search queries that can combine different profile types in the result set. It also supports searches for <see cref="T:Microsoft.Office.Server.Audience.Audience" /> objects.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ProfileSearchManager
{
	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UserProfileApplicationProxy;

	private Guid m_PartitionID;

	private ProfileSearchManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		m_UserProfileApplicationProxy = userProfileApplicationProxy;
		m_PartitionID = partitionID;
	}

	internal static ProfileSearchManager GetProfileSearchManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		return new ProfileSearchManager(userProfileApplicationProxy, partitionID);
	}

	/// <summary>Returns the ProfileSearchManager object for the current <see cref="T:Microsoft.SharePoint.SPServiceContext" />.</summary>
	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.UserProfiles.ProfileSearchManager" />
	/// .</returns>
	public static ProfileSearchManager GetProfileSearchManager()
	{
		return GetProfileSearchManager(SPServiceContext.Current);
	}

	/// <summary>Returns the ProfileSearchManager object for the specified <see cref="T:Microsoft.SharePoint.SPServiceContext" />.</summary>
	/// <param name="context"></param>
	public static ProfileSearchManager GetProfileSearchManager(SPServiceContext context)
	{
		if (null == context)
		{
			throw new ArgumentNullException("context");
		}
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(context);
		Guid partitionID = rawPartitionID;
		return GetProfileSearchManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(context), partitionID);
	}

	/// <summary>Uses the specified search patterns to search for audiences.</summary>
	/// <param name="searchPattern"></param>
	public Microsoft.Office.Server.Audience.Audience[] SearchAudiences(string[] searchPattern)
	{
		AudienceManager audienceManager = new AudienceManager(m_UserProfileApplicationProxy, m_PartitionID);
		return audienceManager.Search(searchPattern);
	}

	/// <summary>Uses the specified search patterns to search for profiles of specified types.</summary>
	/// <param name="searchPatterns"></param>
	/// <param name="sFlags"></param>
	public ProfileBase[] Search(string[] searchPatterns, ProfileSearchFlags sFlags)
	{
		return Search(searchPatterns, sFlags, 0, null);
	}

	public ProfileBase[] Search(string[] searchPatterns, ProfileSearchFlags sFlags, int nSubtypeId, bool? bDeleted)
	{
		List<ProfileBase> list = new List<ProfileBase>();
		if ((sFlags & ProfileSearchFlags.User) == ProfileSearchFlags.User)
		{
			UserProfileManager userProfileManager = new UserProfileManager(m_UserProfileApplicationProxy, m_PartitionID);
			ProfileBase[] array = userProfileManager.Search(searchPatterns, nSubtypeId, bDeleted);
			ProfileBase[] array2 = array;
			foreach (ProfileBase item in array2)
			{
				list.Add(item);
			}
		}
		if ((sFlags & ProfileSearchFlags.Organization) == ProfileSearchFlags.Organization)
		{
			OrganizationProfileManager organizationProfileManager = new OrganizationProfileManager(m_UserProfileApplicationProxy, m_PartitionID);
			ProfileBase[] array3 = organizationProfileManager.Search(searchPatterns, nSubtypeId, bDeleted);
			ProfileBase[] array4 = array3;
			foreach (ProfileBase item2 in array4)
			{
				list.Add(item2);
			}
		}
		if ((sFlags & ProfileSearchFlags.MemberGroup) == ProfileSearchFlags.MemberGroup)
		{
			MemberGroupManager memberGroupManager = new MemberGroupManager(m_UserProfileApplicationProxy, m_PartitionID);
			ProfileBase[] array5 = memberGroupManager.Search(searchPatterns, nSubtypeId, bDeleted);
			ProfileBase[] array6 = array5;
			foreach (ProfileBase item3 in array6)
			{
				list.Add(item3);
			}
		}
		return list.ToArray();
	}
}
