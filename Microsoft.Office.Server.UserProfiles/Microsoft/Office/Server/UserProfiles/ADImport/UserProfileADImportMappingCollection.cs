using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Security;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles.ADImport.Win32;
using Microsoft.Office.Server.Utilities;

namespace Microsoft.Office.Server.UserProfiles.ADImport;

internal sealed class UserProfileADImportMappingCollection : IEnumerable
{
	private readonly Microsoft.Office.Server.Administration.UserProfileApplication m_upa;

	private readonly List<Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping> m_List = new List<Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping>();

	private readonly List<Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping> m_SyncStartTimeSortedList = new List<Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping>();

	private Hashtable m_htConnectionName;

	private bool m_Init;

	private bool supportOUFullImport;

	private bool queryAttributeSyncStatus;

	internal bool SupportOUFullImport
	{
		get
		{
			EnsureList();
			return supportOUFullImport;
		}
	}

	internal Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping this[int index]
	{
		get
		{
			EnsureList();
			return m_List[index];
		}
	}

	internal Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping this[Guid dcId]
	{
		get
		{
			EnsureList();
			foreach (Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping item in m_List)
			{
				if (item.DcId == dcId)
				{
					return item;
				}
			}
			return null;
		}
	}

	internal Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping this[string connectionName]
	{
		get
		{
			EnsureList();
			object obj = m_htConnectionName[connectionName.ToUpper(CultureInfo.CurrentCulture)];
			if (obj != null)
			{
				return m_List[(int)obj];
			}
			return null;
		}
	}

	internal UserProfileADImportMappingCollection(Microsoft.Office.Server.Administration.UserProfileApplication upa)
	{
		m_upa = upa;
		queryAttributeSyncStatus = false;
	}

	internal UserProfileADImportMappingCollection(Microsoft.Office.Server.Administration.UserProfileApplication upa, bool queryAttributeSyncStatus)
	{
		m_upa = upa;
		this.queryAttributeSyncStatus = queryAttributeSyncStatus;
	}

	internal List<Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping> GetSyncStartTimeSortedList()
	{
		EnsureList();
		return m_SyncStartTimeSortedList;
	}

	public IEnumerator<Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping> GetEnumerator()
	{
		EnsureList();
		return m_List.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		EnsureList();
		return m_List.GetEnumerator();
	}

	internal void Add(Guid dcId, string connectionName, string dcName, string rootDn, string filter, bool useSSL, bool useDisabledFilter, string domainName, string userName, SecureString password, byte[] syncCookie)
	{
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_upa.GetProfileDatabaseSqlSession(out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_ADImportAddDCMapping");
			sqlCommand.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = dcId;
			sqlCommand.Parameters.Add("@ConnectionName", SqlDbType.NVarChar, 1000).Value = connectionName;
			sqlCommand.Parameters.Add("@DCName", SqlDbType.NVarChar, 1000).Value = dcName;
			sqlCommand.Parameters.Add("@RootDn", SqlDbType.NVarChar, 1000).Value = rootDn;
			sqlCommand.Parameters.Add("@DCFilter", SqlDbType.NVarChar).Value = filter;
			sqlCommand.Parameters.Add("@DCUseSSL", SqlDbType.Bit).Value = useSSL;
			sqlCommand.Parameters.Add("@DCUseDisabledFilter", SqlDbType.Bit).Value = useDisabledFilter;
			sqlCommand.Parameters.Add("@DCUserName", SqlDbType.NVarChar, 1000).Value = domainName + "\\" + userName;
			sqlCommand.Parameters.Add("@DCPassword", SqlDbType.VarBinary).Value = Encrypt(m_upa, password);
			if (syncCookie == null)
			{
				sqlCommand.Parameters.Add("@SyncCookie", SqlDbType.VarBinary).Value = DBNull.Value;
			}
			else
			{
				sqlCommand.Parameters.Add("@SyncCookie", SqlDbType.VarBinary, syncCookie.Length).Value = syncCookie;
			}
			try
			{
				profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1083459u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportMappingCollection.Remove: {0}.", ex);
				throw;
			}
		}
		InvalidateList();
	}

	internal void SetCredentials(Guid dcId, string domainName, string userName, SecureString password)
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_upa.GetProfileDatabaseSqlSession(out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_ADImportUpdateDCMappingCredentials");
		sqlCommand.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = dcId;
		sqlCommand.Parameters.Add("@DCUserName", SqlDbType.NVarChar, 1000).Value = domainName + "\\" + userName;
		sqlCommand.Parameters.Add("@DCPassword", SqlDbType.VarBinary).Value = Encrypt(m_upa, password);
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			ULS.SendTraceTag(1083460u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UserProfileADImportMappingCollection::SetCredentials :: set credentials on from Connection '{0}' successfully.", this[dcId].RootDn);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1083461u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportMappingCollection.Remove: {0}.", ex);
			throw;
		}
	}

	internal void UpdateExtendedProperties(Guid dcId, string filter, bool useSSL, bool useDisabledFilter)
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_upa.GetProfileDatabaseSqlSession(out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_ADImportUpdateDCMappingExtendedProperties");
		sqlCommand.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = dcId;
		sqlCommand.Parameters.Add("@DCFilter", SqlDbType.NVarChar).Value = filter;
		sqlCommand.Parameters.Add("@DCUseSSL", SqlDbType.Bit).Value = useSSL;
		sqlCommand.Parameters.Add("@DCUseDisabledFilter", SqlDbType.Bit).Value = useDisabledFilter;
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			ULS.SendTraceTag(2142796u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "UserProfileADImportMappingCollection::SetCredentials :: set credentials on from Connection '{0}' successfully.", this[dcId].RootDn);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(2142797u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportMappingCollection.Remove: {0}.", ex);
			throw;
		}
	}

	internal void AddImportOUs(Guid dcId, List<string> importOUs, List<bool> filterOutUnlicensed)
	{
		int num = 0;
		if (importOUs == null)
		{
			throw new ArgumentNullException("importOUs");
		}
		if (filterOutUnlicensed != null && filterOutUnlicensed.Count != importOUs.Count)
		{
			throw new ArgumentException("AddImportOUs: filterOutUnlicensed has " + filterOutUnlicensed.Count + " items, whereas importOUs has " + importOUs.Count + " items!");
		}
		foreach (string importOU in importOUs)
		{
			using (SqlCommand sqlCommand = new SqlCommand())
			{
				string dbSchema;
				SqlSession profileDatabaseSqlSession = m_upa.GetProfileDatabaseSqlSession(out dbSchema);
				sqlCommand.CommandType = CommandType.StoredProcedure;
				sqlCommand.SetCommandText(dbSchema, "profile_ADImportAddImportOUMapping");
				sqlCommand.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = dcId;
				sqlCommand.Parameters.Add("@ImportOU", SqlDbType.NVarChar, 1000).Value = importOU.ToUpper(CultureInfo.InvariantCulture);
				if (filterOutUnlicensed != null)
				{
					sqlCommand.Parameters.Add("@FilterOutUnlicensed", SqlDbType.Bit).Value = filterOutUnlicensed[num];
				}
				try
				{
					profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
				}
				catch (SqlException ex)
				{
					ULS.SendTraceTag(1083462u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportMappingCollection.Add: {0}.", ex);
					throw;
				}
			}
			num = checked(num + 1);
		}
		InvalidateList();
	}

	internal static void AddImportOU(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy, string connectionName, string importOU, bool filterOutUnlicensed)
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = proxy.GetProfileDatabaseSqlSession(out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_ADImportAddImportOUMappingFromConnectionName");
		sqlCommand.Parameters.Add("@ConnectionName", SqlDbType.NVarChar, 1000).Value = connectionName;
		sqlCommand.Parameters.Add("@ImportOU", SqlDbType.NVarChar, 1000).Value = importOU.ToUpper(CultureInfo.InvariantCulture);
		sqlCommand.Parameters.Add("@FilterOutUnlicensed", SqlDbType.Bit).Value = filterOutUnlicensed;
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(3548549u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportMappingCollection.AddImportOU: {0}.", ex);
			throw;
		}
	}

	internal void RemoveImportOUs(Guid dcId, List<string> importOUs)
	{
		foreach (string importOU in importOUs)
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_upa.GetProfileDatabaseSqlSession(out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_ADImportRemoveImportOUMapping");
			sqlCommand.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = dcId;
			sqlCommand.Parameters.Add("@ImportOU", SqlDbType.NVarChar, 1000).Value = importOU.ToUpper(CultureInfo.InvariantCulture);
			try
			{
				profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1083463u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportMappingCollection.Remove: {0}.", ex);
				throw;
			}
		}
		InvalidateList();
	}

	internal static void RemoveImportOU(Microsoft.Office.Server.Administration.UserProfileApplicationProxy proxy, string connectionName, string importOU)
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = proxy.GetProfileDatabaseSqlSession(out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_ADImportRemoveImportOUMappingFromConnectionName");
		sqlCommand.Parameters.Add("@ConnectionName", SqlDbType.NVarChar, 1000).Value = connectionName;
		sqlCommand.Parameters.Add("@ImportOU", SqlDbType.NVarChar, 1000).Value = importOU.ToUpper(CultureInfo.InvariantCulture);
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(3548550u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportMappingCollection.RemoveImportOU: {0}.", ex);
			throw;
		}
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
		m_SyncStartTimeSortedList.Clear();
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_upa.GetProfileDatabaseSqlSession(out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_ADImportGetDCMapping");
			sqlCommand.CommandTimeout = 3600;
			try
			{
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				if (sqlDataReader.HasRows)
				{
					while (sqlDataReader.Read())
					{
						Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping userProfileADImportMapping = new Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping(m_upa, (Guid)sqlDataReader["DCId"], (string)sqlDataReader["ConnectionName"], (string)sqlDataReader["DCName"], (string)sqlDataReader["RootDn"], (string)sqlDataReader["DCFilter"], (bool)sqlDataReader["DCUseSSL"], (bool)sqlDataReader["DCUseDisabledFilter"], (string)sqlDataReader["DCUserName"], (byte[])sqlDataReader["DCPassword"], (sqlDataReader["SyncCookie"] == DBNull.Value) ? null : ((byte[])sqlDataReader["SyncCookie"]));
						if (sqlDataReader.GetName(checked(sqlDataReader.FieldCount - 1)).Equals("SyncEndTime", StringComparison.OrdinalIgnoreCase))
						{
							userProfileADImportMapping.SyncEndTime = ((sqlDataReader["SyncEndTime"] == DBNull.Value) ? ((DateTime?)null) : ((DateTime?)sqlDataReader["SyncEndTime"]));
						}
						m_List.Add(userProfileADImportMapping);
					}
				}
				else
				{
					ULS.SendTraceTag(1083465u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileADImportMappingCollection.EnsureList: no records found in DC map table.");
				}
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1083466u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileADImportMappingCollection.EnsureList: {0}.", ex);
				throw;
			}
		}
		int num = -1;
		int ordinal = -1;
		int num2 = -1;
		int ordinal2 = -1;
		foreach (Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping item in m_List)
		{
			using SqlCommand sqlCommand2 = new SqlCommand();
			string dbSchema2;
			SqlSession profileDatabaseSqlSession2 = m_upa.GetProfileDatabaseSqlSession(out dbSchema2);
			sqlCommand2.CommandType = CommandType.StoredProcedure;
			if (queryAttributeSyncStatus)
			{
				sqlCommand2.SetCommandText(dbSchema2, "profile_ADImportGetImportOUMappingSyncStatus");
			}
			else
			{
				sqlCommand2.SetCommandText(dbSchema2, "profile_ADImportGetImportOUMapping_DCId");
			}
			sqlCommand2.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = item.DcId;
			sqlCommand2.CommandTimeout = 3600;
			try
			{
				using SqlDataReader sqlDataReader2 = profileDatabaseSqlSession2.ExecuteReader(sqlCommand2);
				if (num2 == -2)
				{
					try
					{
						num2 = sqlDataReader2.GetOrdinal("NeedsFullImport");
						supportOUFullImport = true;
					}
					catch (IndexOutOfRangeException)
					{
						num2 = -1;
						supportOUFullImport = false;
					}
				}
				if (sqlDataReader2.HasRows)
				{
					if (num < 0)
					{
						num = sqlDataReader2.GetOrdinal("ImportOU");
						ordinal = sqlDataReader2.GetOrdinal("FilterOutUnlicensed");
						num2 = sqlDataReader2.GetOrdinal("NeedsFullImport");
						if (queryAttributeSyncStatus)
						{
							ordinal2 = sqlDataReader2.GetOrdinal("AttributeSyncStatus");
						}
					}
					while (sqlDataReader2.Read())
					{
						string text = sqlDataReader2.GetString(num);
						bool filterOutUnlicensed = !sqlDataReader2.IsDBNull(ordinal) && sqlDataReader2.GetBoolean(ordinal);
						bool boolean = sqlDataReader2.GetBoolean(num2);
						Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU.AttributeSyncState attributeSyncStatus = Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU.AttributeSyncState.None;
						if (queryAttributeSyncStatus)
						{
							attributeSyncStatus = (Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU.AttributeSyncState)((!sqlDataReader2.IsDBNull(ordinal2)) ? sqlDataReader2.GetInt16(ordinal2) : 0);
						}
						item.ImportOUs.Add(new Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU(item, text.ToUpper(CultureInfo.InvariantCulture), filterOutUnlicensed, boolean, attributeSyncStatus));
					}
				}
				else
				{
					ULS.SendTraceTag(1083467u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileADImportMappingCollection.EnsureList: no records found in OU map table.");
				}
			}
			catch (SqlException ex3)
			{
				ULS.SendTraceTag(1083468u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileADImportMappingCollection.EnsureList: {0}.", ex3);
				throw;
			}
		}
		using (SqlCommand sqlCommand3 = new SqlCommand())
		{
			string dbSchema3;
			SqlSession profileDatabaseSqlSession3 = m_upa.GetProfileDatabaseSqlSession(out dbSchema3);
			sqlCommand3.CommandType = CommandType.StoredProcedure;
			sqlCommand3.SetCommandText(dbSchema3, "profile_ADImportGetDCMappingByStartTime");
			sqlCommand3.CommandTimeout = 3600;
			try
			{
				using SqlDataReader sqlDataReader3 = profileDatabaseSqlSession3.ExecuteReader(sqlCommand3);
				if (sqlDataReader3.HasRows)
				{
					while (sqlDataReader3.Read())
					{
						Guid guid = (Guid)sqlDataReader3["DCId"];
						foreach (Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping item2 in m_List)
						{
							if (item2.DcId == guid)
							{
								m_SyncStartTimeSortedList.Add(item2);
								break;
							}
						}
					}
				}
				else
				{
					ULS.SendTraceTag(1648859u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "UserProfileADImportMappingCollection.EnsureList: no records found in DC map table.");
				}
			}
			catch (SqlException ex4)
			{
				ULS.SendTraceTag(1648860u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileADImportMappingCollection.EnsureList: {0}.", ex4);
				throw;
			}
		}
		m_htConnectionName = new Hashtable();
		for (int i = 0; i < m_List.Count; i = checked(i + 1))
		{
			m_htConnectionName[m_List[i].ConnectionName.ToUpper(CultureInfo.CurrentCulture)] = i;
		}
		m_Init = true;
	}

	private static byte[] GetProtectedKey(Microsoft.Office.Server.Administration.UserProfileApplication upa)
	{
		if (upa.ActiveDirectoryImportPassPhrase == null)
		{
			upa.EnableActiveDirectoryImportJob();
		}
		if (!Microsoft.Office.Server.UserProfiles.ADImport.Win32.SPAdvApi32.DeriveProtectedKey(upa.ActiveDirectoryImportPassPhrase.SecureStringValue, out var rgbProtectedKey, out var sec))
		{
			string text = "UserProfileADImportMappingCollection.ProtectedKey: unable to get protected key: sec = " + sec;
			ULS.SendTraceTag(1083469u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, text);
			throw new UserProfileException(text);
		}
		return rgbProtectedKey;
	}

	private static byte[] Encrypt(Microsoft.Office.Server.Administration.UserProfileApplication upa, SecureString text)
	{
		if (!Microsoft.Office.Server.UserProfiles.ADImport.Win32.SPAdvApi32.EncryptWithProtectedKey(text, GetProtectedKey(upa), out var rgbEncryptedPassphrase, out var sec))
		{
			string text2 = "UserProfileADImportMappingCollection.Encrypt: unable to encrypt: sec = " + sec;
			ULS.SendTraceTag(1083470u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, text2);
			throw new UserProfileException(text2);
		}
		return rgbEncryptedPassphrase;
	}

	internal static SecureString Decrypt(Microsoft.Office.Server.Administration.UserProfileApplication upa, Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMapping mapping, byte[] encrypted, bool fThrow)
	{
		string text = string.Format(CultureInfo.InvariantCulture, "Failed to decrypt connection password for ConnectionForectName '{0}', ConnectionUserName '{1}'.  Please refresh connection credentials.", new object[2] { mapping.DcName, mapping.UserName });
		try
		{
			if (!Microsoft.Office.Server.UserProfiles.ADImport.Win32.SPAdvApi32.DecryptWithProtectedKey(encrypted, GetProtectedKey(upa), out var sstrPassphrase, out var _))
			{
				throw new UserProfileException(text);
			}
			return sstrPassphrase;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1083471u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, text);
			if (fThrow)
			{
				throw new UserProfileException(ex.Message, ex);
			}
			return SPSecureString.FromString(string.Empty);
		}
	}
}
