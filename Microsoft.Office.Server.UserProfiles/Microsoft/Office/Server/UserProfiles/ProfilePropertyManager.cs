using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Manages property definitions for multiple profiles.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ProfilePropertyManager
{
	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UserProfileApplicationProxy;

	private Guid m_partitionID;

	private CorePropertyManager m_CoreManager;

	private ProfileTypePropertyManager m_UserManager;

	private ProfileTypePropertyManager m_GroupManager;

	private ProfileTypePropertyManager m_OrganizationManager;

	private Hashtable m_ProfileSubtypeByName;

	internal Guid PartitionID => m_partitionID;

	private ProfilePropertyManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		m_UserProfileApplicationProxy = userProfileApplicationProxy;
		m_partitionID = partitionID;
		InitializePropertyManagers();
		m_ProfileSubtypeByName = new Hashtable(StringComparer.OrdinalIgnoreCase);
	}

	private void InitializePropertyManagers()
	{
		m_CoreManager = new CorePropertyManager(m_UserProfileApplicationProxy, m_partitionID);
		m_UserManager = new ProfileTypePropertyManager(m_UserProfileApplicationProxy, m_partitionID, m_CoreManager, ProfileType.User);
		m_GroupManager = new Microsoft.Office.Server.UserProfiles.GroupProfileTypePropertyManager(m_UserProfileApplicationProxy, m_partitionID, m_CoreManager);
		m_OrganizationManager = new ProfileTypePropertyManager(m_UserProfileApplicationProxy, m_partitionID, m_CoreManager, ProfileType.Organization);
	}

	/// <summary>Returns the CorePropertyManager object that represents all CoreProperty objects for the current partition.</summary>
	public CorePropertyManager GetCoreProperties()
	{
		return m_CoreManager;
	}

	/// <summary>Returns the ProfileTypePropertyManager that represents all TypeProperty objects for the specified profile type.</summary>
	/// <param name="type"></param>
	public ProfileTypePropertyManager GetProfileTypeProperties(ProfileType type)
	{
		ProfileTypePropertyManager profileTypePropertyManager = null;
		return type switch
		{
			ProfileType.User => m_UserManager, 
			ProfileType.Group => m_GroupManager, 
			ProfileType.Organization => m_OrganizationManager, 
			_ => throw new ArgumentException(StringResourceManager.GetString("ProfileTypeUnknownError")), 
		};
	}

	/// <summary>Returns the ProfileSubtypePropertyManager that represents all SubtypeProperty objects for the specified profile subtype.</summary>
	/// <param name="name">The name of the profile subtype.</param>
	public ProfileSubtypePropertyManager GetProfileSubtypeProperties(string name)
	{
		if (name == null)
		{
			throw new ArgumentNullException("name");
		}
		ProfileSubtypePropertyManager profileSubtypePropertyManager = (ProfileSubtypePropertyManager)m_ProfileSubtypeByName[name.Trim()];
		if (profileSubtypePropertyManager == null)
		{
			string text;
			if ((text = name.Trim()) != null && text == "GroupProfile")
			{
				profileSubtypePropertyManager = new Microsoft.Office.Server.UserProfiles.GroupProfileSubtypePropertyManager(m_UserProfileApplicationProxy, m_partitionID, GetProfileTypeProperties(ProfileType.Group), 3);
			}
			else
			{
				using SqlCommand sqlCommand = new SqlCommand();
				string dbSchema;
				SqlSession profileDatabaseSqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.SetCommandText(dbSchema, "profile_GetProfileList");
				sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
				sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
				SqlParameter sqlParameter = sqlCommand.Parameters.Add("@ProfileName", SqlDbType.NVarChar, 250);
				sqlParameter.Value = name;
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				if (sqlDataReader.Read())
				{
					int profileSubtypeID = (int)sqlDataReader["ProfileSubtypeID"];
					ProfileType type = (ProfileType)(short)sqlDataReader["ProfileTypeID"];
					profileSubtypePropertyManager = new ProfileSubtypePropertyManager(m_UserProfileApplicationProxy, m_partitionID, GetProfileTypeProperties(type), profileSubtypeID);
				}
			}
			if (profileSubtypePropertyManager != null)
			{
				m_ProfileSubtypeByName[name.Trim()] = profileSubtypePropertyManager;
			}
		}
		return profileSubtypePropertyManager;
	}

	/// <summary>Clears all instances of profile property data that are cached in memory.</summary>
	public void Reset()
	{
		InitializePropertyManagers();
		foreach (ProfileSubtypePropertyManager value in m_ProfileSubtypeByName.Values)
		{
			value.Reset();
		}
	}

	internal static ProfilePropertyManager Get(SPServiceContext serviceContext)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		return Get(Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext), partitionID);
	}

	internal static ProfilePropertyManager Get(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		return userProfileApplicationProxy.GetProfilePropertyManager(partitionID);
	}

	internal static ProfilePropertyManager GetInstanceForProxy(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		return new ProfilePropertyManager(userProfileApplicationProxy, partitionID);
	}
}
