using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Creates and manages CoreProperty objects.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class CorePropertyManager : PropertyBaseManager<CoreProperty>
{
	internal CorePropertyManager(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
		: base(userProfileApplicationProxy, partitionID)
	{
		LoadProperties();
	}

	/// <summary>Creates a CoreProperty object.</summary>
	/// <param name="isSection">A Boolean value that determines whether the core property is a section.</param>
	public CoreProperty Create(bool isSection)
	{
		AdminCheck(StringResourceManager.GetString("PropertyAddAccessPermissionError"));
		return new CoreProperty(m_UserProfileApplicationProxy, m_partitionID, isSection);
	}

	internal override SqlCommand LoadPropertyDataFromDB(out SqlSession sqlSession)
	{
		sqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.PartitionID, out var dbSchema);
		SqlCommand sqlCommand = new SqlCommand();
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_GetCorePropertyInfo");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		return sqlCommand;
	}

	protected override CoreProperty CreateManagedClass(IDataRecord record)
	{
		return new CoreProperty(m_UserProfileApplicationProxy, m_partitionID, record);
	}

	protected override int OrderCompare(CoreProperty propertyA, CoreProperty propertyB)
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

	internal override SqlCommand LoadPropertyLocalizationDataFromDB(out SqlSession sqlSession)
	{
		sqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(base.PartitionID, out var dbSchema);
		SqlCommand sqlCommand = new SqlCommand();
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_GetProfilePropertyLoc");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = base.PartitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		return sqlCommand;
	}

	protected override void Remove(string propertyURI, string propertyName, string sectionName)
	{
		AdminCheck(StringResourceManager.GetString("PropertyRemoveAccessPermissionError"));
		ArrayList arrayList = new ArrayList();
		CoreProperty coreProperty = null;
		coreProperty = ((sectionName != null) ? new CoreProperty(m_UserProfileApplicationProxy, m_partitionID, sectionName, isSection: true) : ((propertyURI == null) ? new CoreProperty(m_UserProfileApplicationProxy, m_partitionID, propertyName, isSection: false) : new CoreProperty(m_UserProfileApplicationProxy, m_partitionID, propertyURI)));
		coreProperty.ActionValidate(PropertyBase.DBAction.Delete);
		arrayList.Add(coreProperty);
		PropertyBase.Update(m_UserProfileApplicationProxy, m_partitionID, null, null, arrayList);
		arrayList.Clear();
		Reset();
	}
}
