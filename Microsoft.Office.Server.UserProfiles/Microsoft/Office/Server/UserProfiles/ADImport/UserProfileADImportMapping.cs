using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using System.DirectoryServices;
using System.Globalization;
using System.Security;
using System.Text;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.Flighting;

namespace Microsoft.Office.Server.UserProfiles.ADImport;

internal sealed class UserProfileADImportMapping
{
	private Microsoft.Office.Server.Administration.UserProfileApplication m_upa;

	private Guid m_dcId;

	private string m_connectionName;

	private string m_dcName;

	private string m_rootDN;

	private IList<Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU> m_importOUs = new List<Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU>();

	private string m_userName;

	private byte[] m_encryptedPassword;

	private byte[] m_syncCookie;

	private Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportPropertyMappingCollection propertyMapping;

	private string m_filter;

	private bool m_useSSL;

	private bool m_useDisabledFilter;

	private DateTime? m_syncEndTime;

	internal Guid DcId => m_dcId;

	internal string ConnectionName => m_connectionName;

	internal string DcName => m_dcName;

	internal string Filter => m_filter;

	internal bool UseSSL => m_useSSL;

	internal bool UseDisabledFilter => m_useDisabledFilter;

	internal IList<Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportOU> ImportOUs => m_importOUs;

	internal string UserName
	{
		get
		{
			return m_userName;
		}
		set
		{
			m_userName = value;
		}
	}

	internal string RootDn => m_rootDN;

	internal SecureString Password => Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMappingCollection.Decrypt(m_upa, this, m_encryptedPassword, fThrow: true);

	internal SecureString PasswordNoThrow => Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportMappingCollection.Decrypt(m_upa, this, m_encryptedPassword, fThrow: false);

	internal byte[] SyncCookie
	{
		get
		{
			return m_syncCookie;
		}
		set
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_upa.GetProfileDatabaseSqlSession(out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_ADImportUpdateDCMappingSyncCookie");
			sqlCommand.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = m_dcId;
			if (value == null)
			{
				sqlCommand.Parameters.Add("@SyncCookie", SqlDbType.VarBinary).Value = DBNull.Value;
			}
			else
			{
				sqlCommand.Parameters.Add("@SyncCookie", SqlDbType.VarBinary, value.Length).Value = value;
			}
			try
			{
				profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
				m_syncCookie = value;
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1083477u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportMapping.SyncCookie.set: {0}.", ex);
				throw;
			}
		}
	}

	internal DateTime? SyncEndTime
	{
		get
		{
			return m_syncEndTime;
		}
		set
		{
			m_syncEndTime = value;
		}
	}

	internal Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportPropertyMappingCollection PropertyMapping => propertyMapping;

	internal Microsoft.Office.Server.Administration.UserProfileApplication UserProfileApplication => m_upa;

	internal UserProfileADImportMapping(Microsoft.Office.Server.Administration.UserProfileApplication upa, Guid dcId, string connectionName, string dcName, string rootDn, string filter, bool useSSL, bool useDisabledFilter, string userName, byte[] encryptedPassword, byte[] syncCookie)
	{
		m_upa = upa;
		m_connectionName = connectionName;
		m_dcId = dcId;
		m_dcName = dcName;
		m_rootDN = rootDn;
		m_userName = userName;
		m_encryptedPassword = encryptedPassword;
		m_syncCookie = syncCookie;
		m_filter = filter;
		m_useSSL = useSSL;
		m_useDisabledFilter = useDisabledFilter;
		propertyMapping = new Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportPropertyMappingCollection(upa, dcId, connectionName);
		m_syncEndTime = DateTime.MaxValue;
	}

	internal void GetProfileExportItems(out List<Guid> lastAddedItems, out Dictionary<Guid, string> lastFailedItems, out int countAdds, out int countDeletes, out int countUpdates)
	{
		lastAddedItems = new List<Guid>();
		lastFailedItems = new Dictionary<Guid, string>();
		countAdds = 0;
		countDeletes = 0;
		countUpdates = 0;
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_upa.GetProfileDatabaseSqlSession(out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_ADImportGetProfileExportItems");
		sqlCommand.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = m_dcId;
		try
		{
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			if (sqlDataReader.HasRows)
			{
				while (sqlDataReader.Read())
				{
					if ((Guid)sqlDataReader["ItemId"] == Guid.Empty)
					{
						string[] array = ((string)sqlDataReader["ErrorMessage"]).Split(',');
						if (array.Length == 3)
						{
							countAdds = int.Parse(array[0], CultureInfo.InvariantCulture);
							countDeletes = int.Parse(array[1], CultureInfo.InvariantCulture);
							countUpdates = int.Parse(array[2], CultureInfo.InvariantCulture);
						}
					}
					else if ((bool)sqlDataReader["Success"])
					{
						lastAddedItems.Add((Guid)sqlDataReader["ItemId"]);
					}
					else
					{
						lastFailedItems.Add((Guid)sqlDataReader["ItemId"], (sqlDataReader["ErrorMessage"] == null || sqlDataReader["ErrorMessage"] == DBNull.Value) ? null : ((string)sqlDataReader["ErrorMessage"]));
					}
				}
			}
			else
			{
				ULS.SendTraceTag(1083472u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "UserProfileADImportMapping.GetProfileExportItems: zero rows returned");
			}
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1083473u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportMapping.GetProfileExportItems: {0}.", ex);
			throw;
		}
	}

	internal void AddProfileExportItems(List<Guid> lastAddedItems, Dictionary<Guid, string> lastFailedItems, int countAdds, int countDeletes, int countUpdates)
	{
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_upa.GetProfileDatabaseSqlSession(out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, "profile_ADImportAddProfileExportItems");
			sqlCommand.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = m_dcId;
			sqlCommand.Parameters.Add("@Success", SqlDbType.Bit).Value = true;
			DataTable tvpProfileExportItems = Microsoft.Office.Server.Administration.UserProfileApplication.GetTvpProfileExportItems();
			tvpProfileExportItems.Rows.Add(Guid.Empty, DBNull.Value, string.Format(CultureInfo.InvariantCulture, "{0},{1},{2}", new object[3] { countAdds, countDeletes, countUpdates }));
			SqlParameter sqlParameter = sqlCommand.Parameters.Add("@Items", SqlDbType.Structured);
			sqlParameter.Value = tvpProfileExportItems;
			sqlParameter.TypeName = string.Format(CultureInfo.InvariantCulture, "[{0}].[tvpProfileExportItems]", new object[1] { dbSchema });
			try
			{
				profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(1415198u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportMapping.AddProfileExportItems: {0}.", ex);
				throw;
			}
		}
		using (SqlCommand sqlCommand2 = new SqlCommand())
		{
			string dbSchema2;
			SqlSession profileDatabaseSqlSession2 = m_upa.GetProfileDatabaseSqlSession(out dbSchema2);
			sqlCommand2.CommandType = CommandType.StoredProcedure;
			sqlCommand2.SetCommandText(dbSchema2, "profile_ADImportAddProfileExportItems");
			sqlCommand2.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = m_dcId;
			sqlCommand2.Parameters.Add("@Success", SqlDbType.Bit).Value = true;
			DataTable tvpProfileExportItems2 = Microsoft.Office.Server.Administration.UserProfileApplication.GetTvpProfileExportItems();
			foreach (Guid lastAddedItem in lastAddedItems)
			{
				tvpProfileExportItems2.Rows.Add(lastAddedItem, DBNull.Value, DBNull.Value);
			}
			SqlParameter sqlParameter2 = sqlCommand2.Parameters.Add("@Items", SqlDbType.Structured);
			sqlParameter2.Value = tvpProfileExportItems2;
			sqlParameter2.TypeName = string.Format(CultureInfo.InvariantCulture, "[{0}].[tvpProfileExportItems]", new object[1] { dbSchema2 });
			try
			{
				profileDatabaseSqlSession2.ExecuteNonQuery(sqlCommand2);
			}
			catch (SqlException ex2)
			{
				ULS.SendTraceTag(1083474u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportMapping.AddProfileExportItems: {0}.", ex2);
				throw;
			}
		}
		using SqlCommand sqlCommand3 = new SqlCommand();
		string dbSchema3;
		SqlSession profileDatabaseSqlSession3 = m_upa.GetProfileDatabaseSqlSession(out dbSchema3);
		sqlCommand3.CommandType = CommandType.StoredProcedure;
		sqlCommand3.SetCommandText(dbSchema3, "profile_ADImportAddProfileExportItems");
		sqlCommand3.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = m_dcId;
		sqlCommand3.Parameters.Add("@Success", SqlDbType.Bit).Value = false;
		DataTable tvpProfileExportItems3 = Microsoft.Office.Server.Administration.UserProfileApplication.GetTvpProfileExportItems();
		foreach (KeyValuePair<Guid, string> lastFailedItem in lastFailedItems)
		{
			tvpProfileExportItems3.Rows.Add(lastFailedItem.Key, DBNull.Value, lastFailedItem.Value);
		}
		SqlParameter sqlParameter3 = sqlCommand3.Parameters.Add("@Items", SqlDbType.Structured);
		sqlParameter3.Value = tvpProfileExportItems3;
		sqlParameter3.TypeName = string.Format(CultureInfo.InvariantCulture, "[{0}].[tvpProfileExportItems]", new object[1] { dbSchema3 });
		try
		{
			profileDatabaseSqlSession3.ExecuteNonQuery(sqlCommand3);
		}
		catch (SqlException ex3)
		{
			ULS.SendTraceTag(1083475u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportMapping.AddProfileExportItems: {0}.", ex3);
			throw;
		}
	}

	internal void RemoveProfileExportItems()
	{
		using SqlCommand sqlCommand = new SqlCommand();
		string dbSchema;
		SqlSession profileDatabaseSqlSession = m_upa.GetProfileDatabaseSqlSession(out dbSchema);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.SetCommandText(dbSchema, "profile_ADImportRemoveProfileExportItems");
		sqlCommand.Parameters.Add("@DCId", SqlDbType.UniqueIdentifier).Value = m_dcId;
		try
		{
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(1083476u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "Error calling UserProfileADImportMapping.RemoveProfileExportItems: {0}.", ex);
			throw;
		}
	}

	internal static void GetDCFromPartitionID(Microsoft.Office.Server.Administration.UserProfileApplicationProxy upaProxy, Guid partitionID, bool considerOnlyEdu, out Guid dcId, out string dcName, out string rootDN)
	{
		dcId = Guid.Empty;
		dcName = string.Empty;
		rootDN = string.Empty;
		ULS.SendTraceTag(2471446u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "GetDCFromPartitionID begin: PartitionID = '{0}'.", partitionID.ToString());
		using (Microsoft.Office.Server.UserProfiles.DS.getRevertedSecurityContextIfUnderWebContext())
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			bool isDefaultSchema;
			SqlSession profileDatabaseSqlSession = upaProxy.GetProfileDatabaseSqlSession(out dbSchema, out isDefaultSchema);
			string value = null;
			if (!isDefaultSchema)
			{
				value = upaProxy.GetSynchronizationOUFromPartitionID(partitionID);
				if (string.IsNullOrEmpty(value))
				{
					ULS.SendTraceTag(8242325u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "GetDCFromPartitionID: UPA Proxy does not currently have a SynchronizationOU for PartitionID '{0}'.", partitionID);
					return;
				}
			}
			bool flag = Microsoft.Office.Server.UserProfiles.UserProfileGlobal.IsFlightEnabled(ExpFeatureId.UserProfileUPNRenaming, partitionID);
			string commandText = (flag ? "profile_ADImportGetDCFromPartitionID_fltUserProfileUPNRenaming" : "profile_ADImportGetDCFromPartitionID");
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, commandText);
			try
			{
				if (isDefaultSchema)
				{
					sqlCommand.Parameters.Add("@PartitionID", SqlDbType.UniqueIdentifier).Value = partitionID;
				}
				else
				{
					sqlCommand.Parameters.Add("@SyncOU", SqlDbType.NVarChar, 400).Value = value;
				}
				if (flag)
				{
					sqlCommand.Parameters.Add("@considerOnlyEDU", SqlDbType.Bit).Value = considerOnlyEdu;
					sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
				}
				using (SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand))
				{
					while (sqlDataReader.Read())
					{
						dcId = sqlDataReader.GetGuid(sqlDataReader.GetOrdinal("DCId"));
						dcName = sqlDataReader.GetString(sqlDataReader.GetOrdinal("DCName"));
						rootDN = sqlDataReader.GetString(sqlDataReader.GetOrdinal("RootDN"));
						if (!string.IsNullOrEmpty(dcName))
						{
							ULS.SendTraceTag(2471447u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "GetDCFromPartitionID: PartitionID '{0}' is mapped to DCId '{1}', with DCName '{2}', at rootDN '{3}'.", partitionID, dcId, dcName, rootDN);
							break;
						}
					}
				}
				if (string.IsNullOrEmpty(dcName))
				{
					ULS.SendTraceTag(2471448u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "GetDCFromPartitionID: PartitionID '{0}' is NOT mapped to any DC: skipping...", partitionID);
				}
			}
			catch (SqlException ex)
			{
				ULS.SendTraceTag(2471449u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "GetDCFromPartitionID: PartitionID '{0}', Exception '{1}': skipping...", partitionID, ex);
				dcId = Guid.Empty;
				dcName = string.Empty;
				rootDN = string.Empty;
			}
		}
	}

	internal static void ForceImportItemsWithUPN(Microsoft.Office.Server.Administration.UserProfileApplicationProxy upaProxy, Guid dcId, string dcName, string rootDN, string[] upns)
	{
		if (upaProxy == null)
		{
			throw new ArgumentNullException("upaProxy");
		}
		if (string.IsNullOrEmpty("dcName"))
		{
			throw new ArgumentNullException("dcName");
		}
		if (upns == null || upns.Length <= 0)
		{
			throw new ArgumentNullException("upns");
		}
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, "(|"));
		foreach (string text in upns)
		{
			stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, "(msOnline-UserPrincipalName={0})", new object[1] { text }));
		}
		stringBuilder.Append(string.Format(CultureInfo.InvariantCulture, ")"));
		ForceImportItems(upaProxy, dcId, dcName, rootDN, stringBuilder.ToString());
	}

	internal static void ForceImportItems(Microsoft.Office.Server.Administration.UserProfileApplicationProxy upaProxy, Guid dcId, string dcName, string rootDN, string strQuery)
	{
		if (upaProxy == null)
		{
			throw new ArgumentNullException("upaProxy");
		}
		if (string.IsNullOrEmpty(dcName))
		{
			throw new ArgumentNullException("dcName");
		}
		if (string.IsNullOrEmpty(strQuery))
		{
			throw new ArgumentNullException("strQuery");
		}
		Dictionary<Guid, string> dictionary = new Dictionary<Guid, string>();
		ULS.SendTraceTag(2471450u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ForceImportItems begin: dcId = '{0}', dcName = '{1}', rootDN = '{2}', Query = '{3}'.", dcId, dcName, rootDN, strQuery);
		try
		{
			using (Microsoft.Office.Server.UserProfiles.DS.getRevertedSecurityContextIfUnderWebContext())
			{
				using DirectoryEntry searchRoot = new DirectoryEntry("LDAP://" + dcName);
				using DirectorySearcher directorySearcher = new DirectorySearcher(searchRoot);
				directorySearcher.Filter = strQuery;
				directorySearcher.PageSize = 10;
				directorySearcher.SearchScope = SearchScope.Subtree;
				TimeSpan timeSpan = TimeSpan.FromSeconds(300.0);
				directorySearcher.ReferralChasing = ReferralChasingOption.All;
				directorySearcher.ServerPageTimeLimit = timeSpan;
				directorySearcher.ServerTimeLimit = timeSpan;
				directorySearcher.PropertiesToLoad.Add("objectGuid");
				directorySearcher.PropertiesToLoad.Add("DistinguishedName");
				try
				{
					using SearchResultCollection searchResultCollection = directorySearcher.FindAll();
					foreach (SearchResult item in searchResultCollection)
					{
						string text = string.Empty;
						Guid guid = Guid.Empty;
						try
						{
							byte[] firstPropValue = Microsoft.Office.Server.UserProfiles.DS.GetFirstPropValue<byte[]>(item.Properties, "objectGuid");
							if (firstPropValue != null)
							{
								guid = new Guid(firstPropValue);
								text = Microsoft.Office.Server.UserProfiles.DS.GetFirstPropValue<string>(item.Properties, "DistinguishedName") ?? string.Empty;
								dictionary.Add(guid, "ForceImportItems: DN='" + text + "'");
								ULS.SendTraceTag(2471451u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ForceImportItems found item to import: objGuid = '{0}', DN = '{1}'.", guid, text);
							}
						}
						catch (Exception ex)
						{
							ULS.SendTraceTag(2471452u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ForceImportItems item-level ERROR: objGuid = '{0}', DN = '{1}, Exception = {2}.", guid, text, ex);
						}
					}
				}
				catch (Exception ex2)
				{
					ULS.SendTraceTag(2471453u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ForceImportItems search-level ERROR: dcId = '{0}', dcName = '{1}', rootDN = '{2}', Query = '{3}', Exception = '{4}'", dcId, dcName, rootDN, strQuery, ex2);
					throw;
				}
			}
			if (dictionary.Count > 0)
			{
				Microsoft.Office.Server.UserProfiles.ADImport.UserProfileADImportFailedItems.Add(upaProxy, dcId, dictionary);
				ULS.SendTraceTag(2471454u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Verbose, "ForceImportItems SUCCESS: added '{0}' items to import for dcId = '{1}', dcName = '{2}', rootDN = '{3}', Query = '{4}'.", dictionary.Count, dcId, dcName, rootDN, strQuery);
			}
			else
			{
				ULS.SendTraceTag(2471455u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.Medium, "ForceImportItems WARNING: could not find any items to add: dcId = '{0}', dcName = '{1}', rootDN = '{2}', Query = '{3}'!", dcId, dcName, rootDN, strQuery);
			}
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(2471456u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ForceImportItems top-level ERROR: dcId = '{0}', dcName = '{1}', rootDN = '{2}', Query = '{3}', Exception = '{4}'", dcId, dcName, rootDN, strQuery, ex3);
			throw;
		}
	}
}
