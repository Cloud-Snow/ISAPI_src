using System;
using System.Collections.Generic;
using System.Data.SqlClient;
using System.Security.Permissions;
using Microsoft.SharePoint.CoordinatedStreamBuffer;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.RBSWrapper;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Administration;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPRemoteBlobStorageSettings : SPAutoSerializingObject
{
	private SPContentDatabase m_cdb;

	private SPRemoteBlobStorageSettings m_thisRefreshed;

	[Persisted]
	private bool m_fInstalled;

	[Persisted]
	private string m_providerName;

	[Persisted]
	private int m_rbscolid;

	[Persisted]
	private long m_cbMinimumBlobStorageSize;

	[Persisted]
	private bool m_fEnabled;

	private bool InstalledAtLastCheck
	{
		get
		{
			if (m_thisRefreshed.m_fInstalled)
			{
				return SqlRemoteBlobsAssembly.Installed;
			}
			return false;
		}
	}

	public bool Enabled
	{
		get
		{
			if (InstalledAtLastCheck)
			{
				if (!RbsCollectionId.Valid)
				{
					return m_thisRefreshed.m_fEnabled;
				}
				return true;
			}
			return false;
		}
	}

	internal static bool AbsEnabled => AbsHostServices.GetCurrentContentAbsStore() != null;

	public string ActiveProviderName
	{
		get
		{
			if (!InstalledAtLastCheck)
			{
				return null;
			}
			return m_thisRefreshed.m_providerName;
		}
	}

	public long MinimumBlobStorageSize
	{
		get
		{
			return m_thisRefreshed.m_cbMinimumBlobStorageSize;
		}
		set
		{
			if (value < 0)
			{
				throw SPUtility.GetStandardArgumentException("MinimumBlobStorageSize");
			}
			m_thisRefreshed.m_cbMinimumBlobStorageSize = value;
		}
	}

	internal SPRbsCollectionId RbsCollectionId => new SPRbsCollectionId(m_thisRefreshed.m_rbscolid);

	public SPRemoteBlobStorageSettings()
	{
		m_thisRefreshed = this;
	}

	public bool Installed()
	{
		bool flag = false;
		SqlRemoteBlobSession sqlRemoteBlobSession = new SqlRemoteBlobSession(m_cdb.SqlSession);
		flag = sqlRemoteBlobSession.CheckRbsInstalled();
		if (flag != m_thisRefreshed.m_fInstalled)
		{
			m_thisRefreshed.m_fInstalled = flag;
			UpdateAndRefresh();
		}
		return flag;
	}

	public void Enable()
	{
		try
		{
			SqlRemoteBlobSession sqlRemoteBlobSession = new SqlRemoteBlobSession(m_cdb.SqlSession);
			VerifyInstalled();
			if (sqlRemoteBlobSession.Enable())
			{
				m_thisRefreshed.m_fEnabled = true;
				m_cdb.RbsEnabled = true;
				UpdateAndRefresh();
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(1701868597u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Remote Blob Storage was not enabled: {0}", ex.Message);
			throw;
		}
		ULS.SendTraceTag(1701868598u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Remote Blob Storage enabled");
	}

	public void Disable()
	{
		try
		{
			bool flag = false;
			SqlRemoteBlobSession sqlRemoteBlobSession = new SqlRemoteBlobSession(m_cdb.SqlSession);
			if (RbsCollectionId.Valid)
			{
				try
				{
					sqlRemoteBlobSession.DeleteRbsCollection(RbsCollectionId.Id, fDeferred: true);
				}
				catch (ArgumentException ex)
				{
					ULS.SendTraceTag(963262309u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Unable to delete SqlRemoteBlobCollectionManager with id={0} due to exception {1}. Assuming the collection has already been deleted.", RbsCollectionId.Id, ex.Message);
				}
				catch (InvalidOperationException)
				{
					throw;
				}
				m_thisRefreshed.m_rbscolid = 0;
				m_cdb.RemoteBlobStoreCollectionId = 0;
				flag = true;
			}
			if (m_thisRefreshed.m_fEnabled)
			{
				m_thisRefreshed.m_fEnabled = false;
				m_cdb.RbsEnabled = false;
				flag = true;
			}
			if (flag)
			{
				UpdateAndRefresh();
			}
			sqlRemoteBlobSession.Disable();
		}
		catch (Exception ex3)
		{
			ULS.SendTraceTag(1701868599u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Remote Blob Storage was not disabled: {0}", ex3.Message);
			throw;
		}
		ULS.SendTraceTag(1701868600u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "Remote Blob Storage Disabled");
	}

	public void Migrate()
	{
		if (Enabled && !string.IsNullOrEmpty(ActiveProviderName))
		{
			MigrateToRemoteStorage();
		}
		else
		{
			MigrateToInlineStorage();
		}
	}

	public void SetActiveProviderName(string providerName)
	{
		if (!string.IsNullOrEmpty(providerName))
		{
			VerifyInstalled();
		}
		else
		{
			providerName = null;
		}
		m_thisRefreshed.m_providerName = providerName;
		m_cdb.RemoteBlobStoreProviderName = m_thisRefreshed.m_providerName;
		UpdateAndRefresh();
	}

	public IList<string> GetProviderNames()
	{
		VerifyInstalled();
		SqlRemoteBlobSession sqlRemoteBlobSession = new SqlRemoteBlobSession(m_cdb.SqlSession);
		return sqlRemoteBlobSession.ListProviders();
	}

	internal void SetContentDatabase(SPContentDatabase cdb)
	{
		m_cdb = cdb;
	}

	private void MigrateToRemoteStorage()
	{
		MigrateSiteToStorage(ContentStorage.Rbs);
	}

	private void MigrateToInlineStorage()
	{
		MigrateSiteToStorage(ContentStorage.Inline);
	}

	private void MigrateSiteToStorage(ContentStorage toStorage)
	{
		MigrateRecordsToStorage(SPStreamRecordType.DocStream, toStorage);
	}

	private void MigrateRecordsToStorage(SPStreamRecordType recordType, ContentStorage toStorage)
	{
		Guid value = Guid.Empty;
		Guid value2 = Guid.Empty;
		byte value3 = 0;
		long value4 = 0L;
		while (true)
		{
			List<SPCoordinatedStreamBuffer> list = new List<SPCoordinatedStreamBuffer>();
			List<SPDocumentStreamResult> list2 = new List<SPDocumentStreamResult>();
			List<SPRbsCollectionId> list3 = new List<SPRbsCollectionId>();
			SPSqlCommand sPSqlCommand = null;
			try
			{
				switch (toStorage)
				{
				case ContentStorage.Inline:
					sPSqlCommand = SPStoredProceduresContent.proc_GetStreamsForDBPaged(0, 10, value, value2, value3, value4, true, false);
					break;
				case ContentStorage.Rbs:
					sPSqlCommand = SPStoredProceduresContent.proc_GetStreamsForDBForRbsMigrationPaged(ActiveProviderName, 0, 10, value, value2, value3, value4);
					break;
				}
				using SqlDataReader sqlDataReader = m_cdb.SqlSession.ExecuteReader(sPSqlCommand);
				while (sqlDataReader.Read())
				{
					SPDocumentStreamResult stmResult;
					SPCoordinatedStreamBuffer item = SPCoordinatedStreamBufferFactory.CreateFromStreamRowset(m_cdb.SqlSession, sqlDataReader, startFilling: false, out stmResult);
					list.Add(item);
					list2.Add(stmResult);
					if (toStorage == ContentStorage.Rbs)
					{
						list3.Add(new SPRbsCollectionId(sqlDataReader.GetInt32(13)));
					}
					else
					{
						list3.Add(SPRbsCollectionId.Invalid);
					}
					value = stmResult.siteId;
					value2 = stmResult.docId;
					value3 = stmResult.partition;
					value4 = stmResult.bsn;
				}
			}
			catch
			{
				throw;
			}
			finally
			{
				sPSqlCommand?.Dispose();
			}
			if (list.Count == 0)
			{
				break;
			}
			for (int i = 0; i < list.Count; i++)
			{
				SPCoordinatedStreamBuffer sPCoordinatedStreamBuffer = list[i];
				SPRbsCollectionId rbsCollId = list3[i];
				SPDocumentStreamResult stmResult2 = list2[i];
				sPCoordinatedStreamBuffer.WaitForFullFile();
				SPCoordinatedStreamBufferFactory.WriteStream(sPCoordinatedStreamBuffer, m_cdb, stmResult2, toStorage, rbsCollId, overwrite: true);
				sPCoordinatedStreamBuffer.Shutdown();
			}
		}
	}

	private void VerifyInstalled()
	{
		bool flag = true;
		if (!Installed())
		{
			ULS.SendTraceTag(1718446640u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Remote Blob Storage was not installed in the content database.");
			flag = false;
		}
		if (!SqlRemoteBlobsAssembly.Installed)
		{
			ULS.SendTraceTag(1718446641u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Unexpected, "Remote Blob Storage assembly was not installed.");
			flag = false;
		}
		if (!flag)
		{
			throw new InvalidOperationException(SPResource.GetString("SqlRBSNotInstalled"));
		}
	}

	private void UpdateAndRefresh()
	{
		SPConfigurationDatabase configurationDatabase = m_cdb.ConfigurationDatabase;
		Guid id = m_cdb.Id;
		m_cdb.Update();
		m_cdb = (SPContentDatabase)configurationDatabase.GetObject(id);
		m_thisRefreshed = m_cdb.RemoteBlobStorageSettings;
	}

	internal void OnAttach()
	{
		bool flag = false;
		string remoteBlobStoreProviderName = m_cdb.RemoteBlobStoreProviderName;
		int remoteBlobStoreCollectionId = m_cdb.RemoteBlobStoreCollectionId;
		bool rbsEnabled = m_cdb.RbsEnabled;
		if (remoteBlobStoreProviderName != ActiveProviderName)
		{
			m_thisRefreshed.m_providerName = remoteBlobStoreProviderName;
			flag = true;
		}
		if (remoteBlobStoreCollectionId != RbsCollectionId.Id)
		{
			m_thisRefreshed.m_rbscolid = remoteBlobStoreCollectionId;
			flag = true;
		}
		if (rbsEnabled != m_thisRefreshed.m_fEnabled)
		{
			m_thisRefreshed.m_fEnabled = rbsEnabled;
			flag = true;
		}
		if (flag)
		{
			UpdateAndRefresh();
		}
	}

	internal static void GetProviderIdsFromMap(Dictionary<int, int> rbsProviderMap, out byte[] sourceRbsProviderIds, out byte[] targetRbsProviderIds)
	{
		sourceRbsProviderIds = new byte[rbsProviderMap.Count * 4];
		targetRbsProviderIds = new byte[rbsProviderMap.Count * 4];
		int num = 0;
		foreach (KeyValuePair<int, int> item in rbsProviderMap)
		{
			byte[] bytes = BitConverter.GetBytes(item.Key);
			byte[] bytes2 = BitConverter.GetBytes(item.Value);
			sourceRbsProviderIds[num] = bytes[3];
			sourceRbsProviderIds[num + 1] = bytes[2];
			sourceRbsProviderIds[num + 2] = bytes[1];
			sourceRbsProviderIds[num + 3] = bytes[0];
			targetRbsProviderIds[num] = bytes2[3];
			targetRbsProviderIds[num + 1] = bytes2[2];
			targetRbsProviderIds[num + 2] = bytes2[1];
			targetRbsProviderIds[num + 3] = bytes2[0];
			num += 4;
		}
	}
}
