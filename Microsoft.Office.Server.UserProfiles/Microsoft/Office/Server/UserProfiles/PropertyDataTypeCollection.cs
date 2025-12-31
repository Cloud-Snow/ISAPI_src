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

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents a collection of <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyDataType" /> objects. </summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class PropertyDataTypeCollection : ICollection, IEnumerable
{
	private Microsoft.Office.Server.Administration.UserProfileApplicationProxy m_UserProfileApplicationProxy;

	private Guid m_partitionID;

	private PropertyDataType m_pdtDefault;

	private Hashtable m_htDataTypes;

	private ArrayList m_rglDataTypes;

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyDataType" /> object specified by the data type name.</summary>
	/// <returns> The that contains the <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyDataType" /> object.</returns>
	/// <param name="strTypeName">The data type name.</param>
	public PropertyDataType this[string strTypeName]
	{
		get
		{
			if (strTypeName != null)
			{
				strTypeName = strTypeName.Trim();
			}
			return (PropertyDataType)m_htDataTypes[strTypeName];
		}
	}

	internal PropertyDataType Default => m_pdtDefault;

	/// <summary>Gets the number of <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyDataType" /> objects.</summary>
	/// <returns>The number of <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyDataType" /> objects.</returns>
	public int Count => m_rglDataTypes.Count;

	/// <summary>Gets a value indicating whether access to the <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyDataTypeCollection" /> class is synchronized (thread safe).</summary>
	/// <returns>true if access to the <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyDataTypeCollection" /> object is synchronized (thread safe); otherwise, false.</returns>
	public bool IsSynchronized => false;

	/// <summary>Gets an object that can be used to synchronize access to this collection.</summary>
	/// <returns>An object that can be used to synchronize access to this collection.</returns>
	public object SyncRoot => m_rglDataTypes.SyncRoot;

	private PropertyDataTypeCollection(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		m_UserProfileApplicationProxy = userProfileApplicationProxy;
		m_partitionID = partitionID;
		m_htDataTypes = new Hashtable(StringComparer.Create(CultureInfo.InvariantCulture, ignoreCase: true));
		m_rglDataTypes = new ArrayList();
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_UserProfileApplicationProxy.GetProfileDatabaseSqlSession(m_partitionID, out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_GetDataTypeList");
		sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = m_partitionID;
		sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
		sqlCommand.Parameters.Add("@Collation", SqlDbType.NVarChar, 60).Value = ServerApplication.rgsCollationNames[checked((short)userProfileApplicationProxy.DefaultCollationId)];
		try
		{
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			while (sqlDataReader.Read())
			{
				PropertyDataType propertyDataType = new PropertyDataType(sqlDataReader);
				m_htDataTypes[propertyDataType.Name.Trim()] = propertyDataType;
				if (propertyDataType.IsDefault)
				{
					m_pdtDefault = propertyDataType;
				}
				m_rglDataTypes.Add(propertyDataType);
			}
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1869049722u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "PropertyDataTypeCollection::ctor(): {0}.", ex);
			throw new UserProfileException(StringResourceManager.GetString("Exception_PropertyDataType_cs0"));
		}
	}

	/// <summary>Copies the elements of the <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyDataTypeCollection" /> class to an array, starting at a particular array index.</summary>
	/// <param name="array">An array to which the elements of the <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyDataTypeCollection" /> class are copied.</param>
	/// <param name="index">The starting location in the array to which the elements of the <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyDataTypeCollection" /> class are copied.</param>
	public void CopyTo(Array array, int index)
	{
		m_rglDataTypes.CopyTo(array, index);
	}

	/// <summary>Gets the enumerator for the <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyDataType" /> objects.</summary>
	/// <returns>An that contains the enumerator for the <see cref="T:Microsoft.Office.Server.UserProfiles.PropertyDataType" /> objects.</returns>
	public IEnumerator GetEnumerator()
	{
		IEnumerator enumerator = m_rglDataTypes.GetEnumerator();
		enumerator.Reset();
		return enumerator;
	}

	internal static PropertyDataTypeCollection Get(SPServiceContext serviceContext)
	{
		if (null == serviceContext)
		{
			throw new ArgumentNullException("serviceContext");
		}
		Guid rawPartitionID = Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetRawPartitionID(serviceContext);
		Guid partitionID = rawPartitionID;
		return Get(Microsoft.Office.Server.Administration.UserProfileApplicationProxy.GetProxy(serviceContext), partitionID);
	}

	internal static PropertyDataTypeCollection Get(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		if (null == userProfileApplicationProxy)
		{
			throw new ArgumentNullException("userProfileApplicationProxy");
		}
		return userProfileApplicationProxy.GetPropertyDataTypeCollection(partitionID);
	}

	internal static PropertyDataTypeCollection GetInstanceForProxy(Microsoft.Office.Server.Administration.UserProfileApplicationProxy userProfileApplicationProxy, Guid partitionID)
	{
		return new PropertyDataTypeCollection(userProfileApplicationProxy, partitionID);
	}
}
