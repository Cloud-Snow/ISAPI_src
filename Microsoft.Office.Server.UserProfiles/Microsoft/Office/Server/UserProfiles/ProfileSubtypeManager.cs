using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Creates, deletes, retrieves, and manages profile subtypes for all profile types.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ProfileSubtypeManager
{
	internal const string DEFAULT_USER_PROFILE_NAME = "UserProfile";

	internal const string DEFAULT_ORGANIZATION_PROFILE_NAME = "OrganizationProfile";

	internal const string DEFAULT_GROUP_PROFILE_NAME = "GroupProfile";

	private object lockObject = new object();

	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UserProfileApplicationProxy;

	private Guid m_partitionID;

	private bool m_ProfileSubtypesLoaded;

	private Hashtable m_HashBySubtypeID;

	private Hashtable m_HashBySubtypeName;

	private ArrayList m_UserProfileList;

	private ArrayList m_GroupProfileList;

	private ArrayList m_OrganizationProfileList;

	private ProfileSubtypeManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		m_UserProfileApplicationProxy = userProfileApplicationProxy;
		m_partitionID = partitionID;
		m_HashBySubtypeID = new Hashtable(StringComparer.OrdinalIgnoreCase);
		m_HashBySubtypeName = new Hashtable(StringComparer.OrdinalIgnoreCase);
		m_UserProfileList = new ArrayList();
		m_GroupProfileList = new ArrayList();
		m_OrganizationProfileList = new ArrayList();
	}

	/// <summary>Creates and returns a subtype, with the specified name and display name, for the specified profile type.</summary>
	/// <param name="name"></param>
	/// <param name="displayName"></param>
	/// <param name="typeID"></param>
	public ProfileSubtype CreateSubtype(string name, string displayName, ProfileType typeID)
	{
		LoadProfileSubtypesIfNeeded();
		ProfileSubtype profileSubtype = GetProfileSubtype(name);
		if (profileSubtype != null)
		{
			throw new UserProfileException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfile_ProfileSubtype_Name_Exists"), new object[1] { name }));
		}
		profileSubtype = new ProfileSubtype(m_UserProfileApplicationProxy, m_partitionID, typeID, name, displayName);
		addProfileToManager(profileSubtype);
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy.IncrementDataCacheVersion(m_UserProfileApplicationProxy, m_partitionID);
		return profileSubtype;
	}

	/// <summary>Deletes the specified profile subtype.</summary>
	/// <param name="name"></param>
	public void DeleteSubtype(string name)
	{
		if (name == null)
		{
			throw new ArgumentNullException("name");
		}
		switch (name)
		{
		case "UserProfile":
		case "OrganizationProfile":
		case "GroupProfile":
			throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfile_Cannot_Delete_Default_ProfileSubtype"));
		}
		LoadProfileSubtypesIfNeeded();
		if (!m_HashBySubtypeName.ContainsKey(name.Trim()))
		{
			throw new UserProfileException(string.Format(CultureInfo.InvariantCulture, StringResourceManager.GetString("Exception_UserProfile_Cannot_Delete_ProfileSubtype"), new object[1] { name.Trim() }));
		}
		((ProfileSubtype)m_HashBySubtypeName[name.Trim()]).Delete();
		Microsoft.Office.Server.Administration.UserProfileApplicationProxy.IncrementDataCacheVersion(m_UserProfileApplicationProxy, m_partitionID);
	}

	/// <summary>Gets a count of profile subtypes for the specified <see cref="T:Microsoft.Office.Server.UserProfiles.ProfileType" /> object.</summary>
	/// <param name="typeID"></param>
	public int CountForProfileType(ProfileType typeID)
	{
		int num = -1;
		LoadProfileSubtypesIfNeeded();
		return typeID switch
		{
			ProfileType.User => m_UserProfileList.Count, 
			ProfileType.Group => m_GroupProfileList.Count, 
			ProfileType.Organization => m_OrganizationProfileList.Count, 
			_ => throw new UserProfileException(StringResourceManager.GetString("ProfileTypeUnknownError")), 
		};
	}

	/// <summary>Gets a collection of ProfileSubtype objects associated with the specified profile type.</summary>
	/// <param name="typeID"></param>
	public ICollection GetSubtypesForProfileType(ProfileType typeID)
	{
		ICollection collection = null;
		LoadProfileSubtypesIfNeeded();
		return typeID switch
		{
			ProfileType.User => m_UserProfileList, 
			ProfileType.Group => m_GroupProfileList, 
			ProfileType.Organization => m_OrganizationProfileList, 
			_ => throw new ArgumentException(StringResourceManager.GetString("ProfileTypeUnknownError")), 
		};
	}

	/// <summary>Returns the profile subtype with the specified name.</summary>
	/// <param name="subtypeName"></param>
	public ProfileSubtype GetProfileSubtype(string subtypeName)
	{
		if (subtypeName == null)
		{
			throw new ArgumentNullException("subtypeName");
		}
		LoadProfileSubtypesIfNeeded();
		return (ProfileSubtype)m_HashBySubtypeName[subtypeName.Trim()];
	}

	/// <summary>Returns the profile subtype with the specified subtype identifier.</summary>
	/// <param name="subtypeID"></param>
	public ProfileSubtype GetProfileSubtype(int subtypeID)
	{
		LoadProfileSubtypesIfNeeded();
		return (ProfileSubtype)m_HashBySubtypeID[subtypeID];
	}

	private void addProfileToManager(ProfileSubtype profileSubtype)
	{
		switch (profileSubtype.ProfileType)
		{
		case ProfileType.User:
			m_UserProfileList.Add(profileSubtype);
			break;
		case ProfileType.Group:
			m_GroupProfileList.Add(profileSubtype);
			break;
		case ProfileType.Organization:
			m_OrganizationProfileList.Add(profileSubtype);
			break;
		default:
			throw new ArgumentException(StringResourceManager.GetString("ProfileTypeUnknownError"));
		}
		m_HashBySubtypeName[profileSubtype.Name.Trim()] = profileSubtype;
		m_HashBySubtypeID[profileSubtype.SubtypeID] = profileSubtype;
	}

	private void LoadProfileSubtypesIfNeeded()
	{
		if (m_ProfileSubtypesLoaded)
		{
			return;
		}
		using (new SPLoggingLockTag(6420186u, lockObject))
		{
			if (!m_ProfileSubtypesLoaded)
			{
				LoadProfileSubtypes();
			}
		}
	}

	private void LoadProfileSubtypes()
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(m_partitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_GetProfileList");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = m_partitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		using (SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand))
		{
			while (sqlDataReader.Read())
			{
				ProfileSubtype profileSubtype = new ProfileSubtype(m_UserProfileApplicationProxy, m_partitionID, sqlDataReader);
				addProfileToManager(profileSubtype);
			}
		}
		addProfileToManager(new ProfileSubtype(m_UserProfileApplicationProxy, m_partitionID, ProfileType.Group, "GroupProfile", "GroupProfile"));
		m_ProfileSubtypesLoaded = true;
	}

	/// <summary>Gets the default name for the specified profile type.</summary>
	/// <param name="type"></param>
	public static string GetDefaultProfileName(ProfileType type)
	{
		string text = null;
		return type switch
		{
			ProfileType.User => "UserProfile", 
			ProfileType.Group => "GroupProfile", 
			ProfileType.Organization => "OrganizationProfile", 
			_ => throw new UserProfileException(StringResourceManager.GetString("ProfileTypeUnknownError")), 
		};
	}

	/// <summary>Returns the ProfileSubtypeManager object for the current <see cref="T:Microsoft.SharePoint.SPServiceContext" />.</summary>
	public static ProfileSubtypeManager Get()
	{
		return Get(SPServiceContext.Current);
	}

	/// <summary>Returns the ProfileSubtypeManager object for the specified <see cref="T:Microsoft.SharePoint.SPServiceContext" />.</summary>
	/// <param name="serviceContext"></param>
	public static ProfileSubtypeManager Get(SPServiceContext serviceContext)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		return Get(Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext), partitionID);
	}

	internal static ProfileSubtypeManager Get(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		return userProfileApplicationProxy.GetProfileSubtypeManager(partitionID);
	}

	internal static ProfileSubtypeManager GetInstanceForProxy(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		return new ProfileSubtypeManager(userProfileApplicationProxy, partitionID);
	}
}
