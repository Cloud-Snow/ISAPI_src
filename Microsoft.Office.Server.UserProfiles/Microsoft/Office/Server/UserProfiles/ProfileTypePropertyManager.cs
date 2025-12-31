using System;
using System.Data;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Manages property definitions for profile types.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class ProfileTypePropertyManager : PropertyBaseManager<ProfileTypeProperty>
{
	private ProfileType m_ProfileType;

	private CorePropertyManager m_CorePropertyManager;

	internal CorePropertyManager CorePropertyManager => m_CorePropertyManager;

	internal ProfileTypePropertyManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID, CorePropertyManager manager, ProfileType type)
		: base(userProfileApplicationProxy, partitionID)
	{
		m_ProfileType = type;
		m_CorePropertyManager = manager;
		LoadProperties();
	}

	/// <summary>Creates a new profile type property.</summary>
	/// <param name="coreProperty">The core property on which to base this profile type property.</param>
	public ProfileTypeProperty Create(CoreProperty coreProperty)
	{
		AdminCheck(StringResourceManager.GetString("PropertyAddAccessPermissionError"));
		return new ProfileTypeProperty(m_UserProfileApplicationProxy, m_partitionID, coreProperty, m_ProfileType, isNew: true);
	}

	public sealed override void Reset()
	{
		base.Reset();
	}

	internal sealed override SqlCommand LoadPropertyDataFromDB(out SqlSession sqlSession)
	{
		sqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.PartitionID, out var dbSchema);
		SqlCommand sqlCommand = new SqlCommand();
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_GetProfileTypePropertyInfo");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		SqlParameter sqlParameter = sqlCommand.Parameters.Add("@ProfileTypeID", SqlDbType.Int);
		sqlParameter.Value = checked((short)m_ProfileType);
		return sqlCommand;
	}

	internal sealed override SqlCommand LoadPropertyLocalizationDataFromDB(out SqlSession sqlSession)
	{
		return base.LoadPropertyLocalizationDataFromDB(out sqlSession);
	}

	protected sealed override void PostLoadPropertyDataFromDB(SqlCommand cmd)
	{
		base.PostLoadPropertyDataFromDB(cmd);
	}

	/// <param name="record"></param>
	protected sealed override ProfileTypeProperty CreateManagedClass(IDataRecord record)
	{
		long num = (long)record["PropertyID"];
		CoreProperty coreProperty = null;
		bool flag = (bool)record["IsSection"];
		int num2 = 0;
		bool flag2 = true;
		while (flag2 && num2 <= 1)
		{
			flag2 = false;
			coreProperty = ((!flag) ? m_CorePropertyManager.GetPropertyById(num) : m_CorePropertyManager.GetSectionById(num));
			if (coreProperty == null && num2 == 0)
			{
				flag2 = true;
				m_CorePropertyManager.Reset();
				ULS.SendTraceTag(3981517u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "There is a cache miss for property {0} in m_CorePropertyManager. Resetting and retrying", num);
			}
			else if (coreProperty == null)
			{
				ULS.SendTraceTag(3981518u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "There is a cache miss for property {0} in m_CorePropertyManager. Could not retrieve the property even after reset.", num);
				return null;
			}
			num2 = checked(num2 + 1);
		}
		return new ProfileTypeProperty(m_UserProfileApplicationProxy, m_partitionID, coreProperty, record);
	}

	/// <summary>Compares the display order of two profile type properties.</summary>
	/// <param name="propertyA"></param>
	/// <param name="propertyB"></param>
	protected override int OrderCompare(ProfileTypeProperty propertyA, ProfileTypeProperty propertyB)
	{
		if (propertyA.PropertyID < propertyB.PropertyID)
		{
			return -1;
		}
		if (propertyA.PropertyID == propertyB.PropertyID)
		{
			return 0;
		}
		return 1;
	}

	/// <summary>Removes the property with the specified URI and property or section name from the database.</summary>
	/// <param name="propertyURI"></param>
	/// <param name="propertyName"></param>
	/// <param name="sectionName"></param>
	protected override void Remove(string propertyURI, string propertyName, string sectionName)
	{
		AdminCheck(StringResourceManager.GetString("PropertyRemoveAccessPermissionError"));
		CoreProperty property = m_CorePropertyManager.GetProperty(propertyURI, propertyName, null, sectionName, null);
		ProfileTypeProperty property2 = new ProfileTypeProperty(m_UserProfileApplicationProxy, m_partitionID, property, m_ProfileType, isNew: false);
		Remove(property2);
	}
}
