using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Utilities;

namespace Microsoft.Office.Server.UserProfiles.ADImport;

internal class UserProfileADImportPropertyMappingCollection : IEnumerable
{
	private Microsoft.Office.Server.Administration.UserProfileApplication m_upa;

	private string m_connectionName;

	private Guid m_dcId;

	private List<Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportPropertyMapping> m_List = new List<Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportPropertyMapping>();

	private bool m_Init;

	private Hashtable m_htProfilePropertyInfo;

	internal string ConnectionName => m_connectionName;

	internal Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportPropertyMapping this[int index]
	{
		get
		{
			EnsureList();
			return m_List[index];
		}
	}

	internal Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportPropertyMapping this[string profileProperty]
	{
		get
		{
			EnsureList();
			object obj = m_htProfilePropertyInfo[profileProperty];
			if (obj != null)
			{
				return m_List[(int)obj];
			}
			return null;
		}
	}

	internal UserProfileADImportPropertyMappingCollection(Microsoft.Office.Server.Administration.UserProfileApplication upa, Guid dcId, string connectionName)
	{
		m_upa = upa;
		m_dcId = dcId;
		m_connectionName = connectionName;
		EnsureList();
	}

	public IEnumerator<Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportPropertyMapping> GetEnumerator()
	{
		EnsureList();
		return m_List.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		EnsureList();
		return m_List.GetEnumerator();
	}

	internal void Add(string dcAttribute, string profileProperty, Guid partitionId)
	{
		bool isDefaultSchema;
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_upa.GetProfileDatabaseSqlSession(partitionId, out dbSchema, out isDefaultSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_ADImportAddDCPropertyMapping");
			partitionId = Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration.DefaultPartitionId;
			sqlCommand.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = m_dcId;
			sqlCommand.Parameters.Add("@DCAttribute", SqlDbType.NVarChar, 1000).Value = dcAttribute;
			sqlCommand.Parameters.Add("@ProfileProperty", SqlDbType.NVarChar, 1000).Value = profileProperty;
			sqlCommand.Parameters.Add("@PartitionID", SqlDbType.UniqueIdentifier).Value = partitionId;
			try
			{
				profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1344786u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportPropertyMappingCollection.Remove: {0}.", ex);
				throw;
			}
		}
		if (!isDefaultSchema)
		{
			using SqlCommand sqlCommand2 = new SqlCommand();
			string dbSchema2;
			SqlSession profileDatabaseSqlSession2 = m_upa.GetProfileDatabaseSqlSession(out dbSchema2);
			sqlCommand2.CommandType = CommandType.StoredProcedure;
			sqlCommand2.SetCommandText(dbSchema2, "profile_ADImportResetDCMappingSyncCookie");
			sqlCommand2.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = m_dcId;
			try
			{
				profileDatabaseSqlSession2.ExecuteNonQuery(sqlCommand2);
			}
			catch (SqlException ex2)
			{
				ULS.SendTraceTag(5845590u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportPropertyMappingCollection.Remove: {0}.", ex2);
				throw;
			}
		}
		InvalidateList();
	}

	internal void AddConstantMapping(string constantValue, string profileProperty, Guid partitionId)
	{
		bool isDefaultSchema;
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_upa.GetProfileDatabaseSqlSession(partitionId, out dbSchema, out isDefaultSchema);
			sqlCommand.SetCommandText(dbSchema, "profile_ADImportAddDCConstantPropertyMapping");
			sqlCommand.CommandType = CommandType.StoredProcedure;
			partitionId = Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration.DefaultPartitionId;
			sqlCommand.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = m_dcId;
			sqlCommand.Parameters.Add("@ConstantValue", SqlDbType.NVarChar, 1000).Value = constantValue;
			sqlCommand.Parameters.Add("@ProfileProperty", SqlDbType.NVarChar, 1000).Value = profileProperty;
			sqlCommand.Parameters.Add("@PartitionID", SqlDbType.UniqueIdentifier).Value = partitionId;
			try
			{
				profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1401546u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportPropertyMappingCollection.Remove: {0}.", ex);
				throw;
			}
		}
		if (!isDefaultSchema)
		{
			using SqlCommand sqlCommand2 = new SqlCommand();
			string dbSchema2;
			SqlSession profileDatabaseSqlSession2 = m_upa.GetProfileDatabaseSqlSession(out dbSchema2);
			sqlCommand2.CommandType = CommandType.StoredProcedure;
			sqlCommand2.SetCommandText(dbSchema2, "profile_ADImportResetDCMappingSyncCookie");
			sqlCommand2.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = m_dcId;
			try
			{
				profileDatabaseSqlSession2.ExecuteNonQuery(sqlCommand2);
			}
			catch (SqlException ex2)
			{
				ULS.SendTraceTag(5845591u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportPropertyMappingCollection.Remove: {0}.", ex2);
				throw;
			}
		}
		InvalidateList();
	}

	internal void Remove(string profileProperty)
	{
		Remove(profileProperty, SPServiceApplicationUtilities.DefaultPartitionId);
	}

	internal void Remove(string profileProperty, Guid partitionId)
	{
		Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportPropertyMapping userProfileADImportPropertyMapping = this[profileProperty];
		if (userProfileADImportPropertyMapping == null)
		{
			throw new ArgumentException(string.Empty, "profileProperty");
		}
		bool isDefaultSchema;
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_upa.GetProfileDatabaseSqlSession(partitionId, out dbSchema, out isDefaultSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_ADImportRemovePropertyMapping");
			Guid defaultPartitionId = Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration.DefaultPartitionId;
			sqlCommand.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = m_dcId;
			sqlCommand.Parameters.Add("@ProfileProperty", SqlDbType.NVarChar, 1000).Value = profileProperty;
			sqlCommand.Parameters.Add("@PartitionID", SqlDbType.UniqueIdentifier).Value = defaultPartitionId;
			try
			{
				profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1344787u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportPropertyMappingCollection.Remove: {0}.", ex);
				throw;
			}
		}
		using (SqlCommand sqlCommand2 = new SqlCommand())
		{
			string dbSchema2;
			SqlSession profileDatabaseSqlSession2 = m_upa.GetProfileDatabaseSqlSession(partitionId, out dbSchema2);
			sqlCommand2.CommandType = CommandType.StoredProcedure;
			sqlCommand2.SetCommandText(dbSchema2, "profile_ADImportRemoveConstantPropertyMapping");
			Guid defaultPartitionId2 = Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration.DefaultPartitionId;
			sqlCommand2.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = m_dcId;
			sqlCommand2.Parameters.Add("@ProfileProperty", SqlDbType.NVarChar, 1000).Value = profileProperty;
			sqlCommand2.Parameters.Add("@PartitionID", SqlDbType.UniqueIdentifier).Value = defaultPartitionId2;
			try
			{
				profileDatabaseSqlSession2.ExecuteNonQuery(sqlCommand2);
			}
			catch (SqlException ex2)
			{
				ULS.SendTraceTag(1401547u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportPropertyMappingCollection.Remove Constant Property Mapping: {0}.", ex2);
				throw;
			}
		}
		if (!isDefaultSchema)
		{
			using SqlCommand sqlCommand3 = new SqlCommand();
			string dbSchema3;
			SqlSession profileDatabaseSqlSession3 = m_upa.GetProfileDatabaseSqlSession(out dbSchema3);
			sqlCommand3.CommandType = CommandType.StoredProcedure;
			sqlCommand3.SetCommandText(dbSchema3, "profile_ADImportResetDCMappingSyncCookie");
			sqlCommand3.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = m_dcId;
			try
			{
				profileDatabaseSqlSession3.ExecuteNonQuery(sqlCommand3);
			}
			catch (SqlException ex3)
			{
				ULS.SendTraceTag(5845592u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportPropertyMappingCollection.Remove: {0}.", ex3);
				throw;
			}
		}
		InvalidateList();
	}

	private void InvalidateList()
	{
		m_Init = false;
	}

	private void EnsureList()
	{
		if (m_Init)
		{
			return;
		}
		m_List.Clear();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_upa.GetProfileDatabaseSqlSession(Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration.DefaultPartitionId, out dbSchema);
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = m_dcId;
			sqlCommand.CommandTimeout = 3600;
			try
			{
				sqlCommand.SetCommandText(dbSchema, "profile_ADImportGetPropertyMappingForDC");
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				if (sqlDataReader.HasRows)
				{
					while (sqlDataReader.Read())
					{
						Guid guid = (Guid)sqlDataReader["PartitionID"];
						if (!(guid != Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration.DefaultPartitionId))
						{
							m_List.Add(new Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportPropertyMapping((Guid)sqlDataReader["DCId"], (string)sqlDataReader["DCAttribute"], (string)sqlDataReader["PropertyName"], isConstantMapping: false, string.Empty));
						}
					}
				}
				else
				{
					ULS.SendTraceTag(1344788u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileADImportJob: no records found in DC map table.");
				}
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1344789u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileADImportPropertyMappingCollection.EnsureList: {0}.", ex);
			}
		}
		using (SqlCommand sqlCommand2 = new SqlCommand())
		{
			sqlCommand2.CommandType = CommandType.StoredProcedure;
			sqlCommand2.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = m_dcId;
			sqlCommand2.CommandTimeout = 3600;
			try
			{
				sqlCommand2.SetCommandText(dbSchema, "profile_ADImportGetConstantPropertyMappingForDC");
				using SqlDataReader sqlDataReader2 = profileDatabaseSqlSession.ExecuteReader(sqlCommand2);
				if (sqlDataReader2.HasRows)
				{
					while (sqlDataReader2.Read())
					{
						Guid guid2 = (Guid)sqlDataReader2["PartitionID"];
						if (!(guid2 != Microsoft.Office.Server.UserProfiles.ADImport.ProfileConfiguration.DefaultPartitionId))
						{
							m_List.Add(new Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportPropertyMapping((Guid)sqlDataReader2["DCId"], string.Empty, (string)sqlDataReader2["PropertyName"], isConstantMapping: true, (string)sqlDataReader2["ConstantValue"]));
						}
					}
				}
				else
				{
					ULS.SendTraceTag(1401548u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileADImportJob: no records found in DC map table.");
				}
			}
			catch (SqlException ex2)
			{
				ULS.SendTraceTag(1401549u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileADImportPropertyMappingCollection.EnsureList: {0}.", ex2);
			}
		}
		m_htProfilePropertyInfo = new Hashtable();
		for (int i = 0; i < m_List.Count; i = checked(i + 1))
		{
			m_htProfilePropertyInfo[m_List[i].ProfileProperty] = i;
		}
		m_Init = true;
	}
}
