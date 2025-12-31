using System;
using System.Data;
using System.Data.SqlClient;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Administration;

internal class ConfigPropertyItems
{
	private long m_DelayBetweenLastModifiedCollectionSeconds;

	private int m_MaximumObjectQueueThreshold;

	private int m_MaximumFailedQueueThreshold;

	private double m_MaximumAgeInMinutesThreshold;

	private double m_MaximumAgeInMinutesFailedQueueThreshold;

	private long m_MaximumAgeOfADImportAfterPasswordDecryptFailureInSeconds;

	private long m_MaximumAgeOfADImportInSeconds;

	private long m_MaximumAgeOfADImportItemInSeconds;

	private byte m_MaximumRetriesThreshold;

	private double maximumAgeInHoursSinceLastWssContentDBSync;

	private byte minimumContentDBsOutOfSyncThreshold;

	private DateTime m_SettingsLastRefreshedTime;

	private int m_SettingsRefreshMinutes;

	private int m_MaximumWssPerDbSyncJobsPerTimerServiceServer;

	private int m_MaximumWssPerDbSyncJobsPerSQLServer;

	private int m_MaximumWssPerDbSyncJobsIfNotUsingUPAChangeLog;

	internal long DelayBetweenLastModifiedCollectionSeconds => m_DelayBetweenLastModifiedCollectionSeconds;

	internal int MaximumObjectQueueThreshold => m_MaximumObjectQueueThreshold;

	internal int MaximumFailedQueueThreshold => m_MaximumFailedQueueThreshold;

	internal double MaximumAgeInMinutesThreshold => m_MaximumAgeInMinutesThreshold;

	internal double MaximumAgeInMinutesFailedQueueThreshold => m_MaximumAgeInMinutesFailedQueueThreshold;

	internal long MaximumAgeOfADImportAfterPasswordDecryptFailureInSeconds => m_MaximumAgeOfADImportAfterPasswordDecryptFailureInSeconds;

	internal long MaximumAgeOfADImportInSeconds => m_MaximumAgeOfADImportInSeconds;

	internal long MaximumAgeOfADImportItemInSeconds => m_MaximumAgeOfADImportItemInSeconds;

	internal byte MaximumRetriesThreshold => m_MaximumRetriesThreshold;

	internal double MaximumAgeInHoursSinceLastWssContentDBSync => maximumAgeInHoursSinceLastWssContentDBSync;

	internal byte MinimumContentDBsOutOfSyncThreshold => minimumContentDBsOutOfSyncThreshold;

	internal DateTime SettingsLastRefreshedTime
	{
		get
		{
			return m_SettingsLastRefreshedTime;
		}
		set
		{
			m_SettingsLastRefreshedTime = value;
		}
	}

	public TimeSpan SettingsRefreshMinutesInterval => new TimeSpan(0, m_SettingsRefreshMinutes, 0);

	internal int MaximumWssPerDbSyncJobsPerTimerServiceServer => m_MaximumWssPerDbSyncJobsPerTimerServiceServer;

	internal int MaximumWssPerDbSyncJobsPerSQLServer => m_MaximumWssPerDbSyncJobsPerSQLServer;

	internal int MaximumWssPerDbSyncJobsIfNotUsingUPAChangeLog => m_MaximumWssPerDbSyncJobsIfNotUsingUPAChangeLog;

	internal ConfigPropertyItems()
	{
		m_DelayBetweenLastModifiedCollectionSeconds = 60L;
		m_MaximumObjectQueueThreshold = 70;
		m_MaximumFailedQueueThreshold = 70;
		m_MaximumAgeInMinutesThreshold = 15.0;
		m_MaximumAgeInMinutesFailedQueueThreshold = 15.0;
		m_MaximumAgeOfADImportAfterPasswordDecryptFailureInSeconds = 43200L;
		m_MaximumAgeOfADImportInSeconds = 86400L;
		m_MaximumAgeOfADImportItemInSeconds = 86400L;
		m_MaximumRetriesThreshold = 5;
		m_SettingsLastRefreshedTime = DateTime.MinValue;
		m_SettingsRefreshMinutes = 10;
		maximumAgeInHoursSinceLastWssContentDBSync = 72.0;
		minimumContentDBsOutOfSyncThreshold = 2;
		m_MaximumWssPerDbSyncJobsPerTimerServiceServer = 2;
		m_MaximumWssPerDbSyncJobsPerSQLServer = 2;
		m_MaximumWssPerDbSyncJobsIfNotUsingUPAChangeLog = 10;
	}

	internal void RefreshValues(SqlSession sqlSession)
	{
		if (!(SettingsLastRefreshedTime < DateTime.Now - SettingsRefreshMinutesInterval))
		{
			return;
		}
		using SqlCommand sqlCommand = new SqlCommand();
		string commandText = "SELECT * FROM [dbo].[ConfigPropertyValues]";
		sqlCommand.CommandText = commandText;
		sqlCommand.CommandType = CommandType.Text;
		try
		{
			SqlDataReader sqlDataReader = sqlSession.ExecuteReader(sqlCommand);
			while (sqlDataReader.Read())
			{
				switch (sqlDataReader.GetString(0).ToLowerInvariant())
				{
				case "delaybetweenlastmodifiedcollectionseconds":
					m_DelayBetweenLastModifiedCollectionSeconds = sqlDataReader.GetInt32(1);
					break;
				case "maximumobjectqueuethreshold":
					m_MaximumObjectQueueThreshold = sqlDataReader.GetInt32(1);
					break;
				case "maximumfailedqueuethreshold":
					m_MaximumFailedQueueThreshold = sqlDataReader.GetInt32(1);
					break;
				case "maximumagethreshold":
					m_MaximumAgeInMinutesThreshold = sqlDataReader.GetInt32(1);
					break;
				case "maximumagefailedqueuethreshold":
					m_MaximumAgeInMinutesFailedQueueThreshold = sqlDataReader.GetInt32(1);
					break;
				case "maximumageofadimportafterpassworddecryptfailureinseconds":
					m_MaximumAgeOfADImportAfterPasswordDecryptFailureInSeconds = sqlDataReader.GetInt32(1);
					break;
				case "maximumageofadimportinseconds":
					m_MaximumAgeOfADImportInSeconds = sqlDataReader.GetInt32(1);
					break;
				case "maximumageofadimportiteminseconds":
					m_MaximumAgeOfADImportItemInSeconds = sqlDataReader.GetInt32(1);
					break;
				case "maximumretriesthreshold":
					m_MaximumRetriesThreshold = sqlDataReader.GetByte(1);
					break;
				case "settingsrefreshminutes":
					m_SettingsRefreshMinutes = sqlDataReader.GetInt32(1);
					break;
				case "maximumageinhourssincelastwsscontentdbsync":
					maximumAgeInHoursSinceLastWssContentDBSync = sqlDataReader.GetInt32(1);
					break;
				case "minimumcontentdbsoutofsyncthreshold":
					minimumContentDBsOutOfSyncThreshold = sqlDataReader.GetByte(1);
					break;
				case "maximumwssperdbsyncJobsPerTimerServiceServer":
					m_MaximumWssPerDbSyncJobsPerTimerServiceServer = sqlDataReader.GetInt32(1);
					break;
				case "maximumwssperdbsyncJobsPerSQLServer":
					m_MaximumWssPerDbSyncJobsPerSQLServer = sqlDataReader.GetInt32(1);
					break;
				case "maximumsssperdbsyncjobsifnotusingupachangelog":
					m_MaximumWssPerDbSyncJobsIfNotUsingUPAChangeLog = sqlDataReader.GetInt32(1);
					break;
				}
			}
			SettingsLastRefreshedTime = DateTime.Now;
		}
		catch (SqlException ex)
		{
			ULS.SendTraceTag(7917721u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ConfigPropertyItems.RefreshSettings: Failed to get the settings from the DB, Exception: {0}", ex);
		}
	}
}
