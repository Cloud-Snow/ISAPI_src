using System;
using System.Collections;
using System.Data;
using System.Data.SqlClient;
using System.Globalization;
using System.Threading;
using Microsoft.Office.Server.Administration;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Server.Audience;

internal class AudienceJobClass
{
	private Guid m_ApplicationId;

	private string m_AudienceName;

	private int m_ForceRun;

	private ArrayList m_AudienceList;

	private ManualResetEvent m_MainThreadEvent;

	private Guid m_partitionID;

	private Guid PartitionID => m_partitionID;

	private Microsoft.Office.Server.Administration.UserProfileApplication UserProfileApplication => SPFarm.Local.GetObject(m_ApplicationId) as Microsoft.Office.Server.Administration.UserProfileApplication;

	public AudienceJobClass(Guid ApplicationId, string AudienceName, int ForceRun, ManualResetEvent Event, Guid partitionID)
	{
		m_ApplicationId = ApplicationId;
		m_AudienceName = AudienceName;
		m_ForceRun = ForceRun;
		m_MainThreadEvent = Event;
		m_partitionID = partitionID;
	}

	public void GoCancel()
	{
		_Log("GOCancel=>Start Job Process: StartTime={0}; ApplicationId={1}", DateTime.Now, m_ApplicationId);
		_CancelJob();
		CloseJob();
		_Log("GOCancel=>Finish job process: EndTime={0}; ApplicationId={1}", DateTime.Now, m_ApplicationId);
	}

	public void Go()
	{
		bool flag = false;
		DateTime AudienceLastStart = new DateTime(1753, 2, 1);
		ULSEvent.eventSpsAudienceCompilationStarted.Send();
		_Log("Starting audience compilation job");
		_Log("GO=>Start Job Process: StartTime={0}; ApplicationId={1}", DateTime.Now, m_ApplicationId);
		try
		{
			flag = _JobStart(ref AudienceLastStart, bSingleAudience: false);
			if (flag)
			{
				_RunJob(ref AudienceLastStart);
			}
		}
		catch (Exception ex)
		{
			ULSEvent.eventSpsAudienceCompilationFailed.Send(ex.Message);
			_LogCritical("GO=>Audience calculation canceled because of exception. ApplicationId={0}, Exception message ={1}", m_ApplicationId, ex.Message);
		}
		finally
		{
			if (flag)
			{
				_JobEnd(bSingleAudience: false);
			}
			_Log("GO=>Finish job process: EndTime={0}; ApplicationId={1}", DateTime.Now, m_ApplicationId);
			_Log("Audience compilation job finished");
			ULSEvent.eventSpsAudienceCompilationFinished.Send();
			CloseJob();
		}
	}

	public void GoSingle()
	{
		bool flag = false;
		DateTime AudienceLastStart = new DateTime(1753, 2, 1);
		ULSEvent.eventSpsAudienceCompilationStarted.Send();
		_Log("Starting single audience compilation job");
		_Log("GoSingle=>Start Job Process for single audience calculation: StartTime={0}; ApplicationId={1}; Audience Name ={2}. ", DateTime.Now, m_ApplicationId, m_AudienceName);
		try
		{
			flag = _JobStart(ref AudienceLastStart, bSingleAudience: true);
			if (flag)
			{
				_DoTheCalculation(m_AudienceName, 0, ref AudienceLastStart);
				_CleanUpCalculation(m_AudienceName, 0);
			}
		}
		catch (Exception ex)
		{
			ULSEvent.eventSpsSingleAudienceCompilationError.Send(m_AudienceName, ex.Message);
			_LogCritical("GO=>Audience calculation canceled because of exception. ApplicationId={0}, Exception message ={1}", m_ApplicationId, ex.Message);
		}
		finally
		{
			if (flag)
			{
				_JobEnd(bSingleAudience: true);
			}
			_Log("GoSingle=>Finish job process for single audience calculation: EndTime={0}; ApplicationId={1}; Audience Name ={2}.", DateTime.Now, m_ApplicationId, m_AudienceName);
			_Log("Single audience compilation job finished");
			ULSEvent.eventSpsAudienceCompilationFinished.Send();
			CloseJob();
		}
	}

	private bool _JobStart(ref DateTime AudienceLastStart, bool bSingleAudience)
	{
		SPUtility.ValidateFormDigest();
		DateTime dateTime = DateTime.MinValue;
		bool flag = false;
		DateTime dateTime2 = DateTime.MinValue;
		bool flag2 = false;
		try
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = UserProfileApplication.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.Audience.AudienceCalGlobal.ORGLE_Job_Start);
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@bSingleAudience", SqlDbType.Bit).Value = (bSingleAudience ? 1 : 0);
			using (SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand))
			{
				while (sqlDataReader.Read())
				{
					if (sqlDataReader["ADImportTime"] != DBNull.Value)
					{
						dateTime = (DateTime)sqlDataReader["ADImportTime"];
					}
					flag = (bool)sqlDataReader["AudienceInProcess"];
					if (sqlDataReader["AudienceLastStartTime"] != DBNull.Value)
					{
						AudienceLastStart = (DateTime)sqlDataReader["AudienceLastStartTime"];
					}
					if (sqlDataReader["AudienceLastEndTime"] != DBNull.Value)
					{
						dateTime2 = (DateTime)sqlDataReader["AudienceLastEndTime"];
					}
					flag2 = (bool)sqlDataReader["JobRun"];
				}
			}
			_Log("ORGLE_Job_Start =>original state: ADLastStartTime={0}, bAudienceInprogress={1}, AudienceLastStart={2}, AudienceLastEnd={3}, JobRun={4}", dateTime, flag, AudienceLastStart, dateTime2, flag2);
		}
		catch (Exception ex)
		{
			_SQLLog(m_ApplicationId, null, Microsoft.Office.Server.Audience.AudienceCalGlobal.ERROR_START, 0L, "ORGLE_Job_Start encountered exception, error msg={0}, call source={1}", ex.Message, ex.Source);
			throw;
		}
		finally
		{
			if (!flag2)
			{
				_SQLLog(m_ApplicationId, null, Microsoft.Office.Server.Audience.AudienceCalGlobal.ERROR_STARTJOB_LOCK, 0L, "ORGLE_Job_Start: job cancled since another audience calculation job is in progress.");
			}
		}
		return flag2;
	}

	private void _RunJob(ref DateTime AudienceLastStart)
	{
		SPUtility.ValidateFormDigest();
		_Log("  _RunJob =>go through each Audience and do the calculation, ApplicationId={0}, CurrentTime={1}", m_ApplicationId, DateTime.Now);
		try
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = UserProfileApplication.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.Audience.AudienceCalGlobal.ORGLE_GetOrgleListAll);
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
			while (sqlDataReader.Read())
			{
				if (m_AudienceList == null)
				{
					m_AudienceList = new ArrayList();
				}
				if (StringSupport.StringCompareInvariantCulture(Microsoft.Office.Server.Audience.AudienceCalGlobal.AUDIENCE_ALLUSER, (string)sqlDataReader["OrgleName"], ignoreCase: true) != 0)
				{
					m_AudienceList.Add((string)sqlDataReader["OrgleName"]);
				}
			}
		}
		catch (Exception ex)
		{
			_LogCritical("ORGLE_GetOrgleListAll encountered exception, error msg={0}, call source={1}", ex.Message, ex.Source);
			throw;
		}
		if (m_AudienceList == null)
		{
			return;
		}
		for (int i = 0; i < m_AudienceList.Count; i = checked(i + 1))
		{
			if (!_Continue())
			{
				break;
			}
			_DoTheCalculation((string)m_AudienceList[i], i, ref AudienceLastStart);
			_CleanUpCalculation((string)m_AudienceList[i], i);
		}
	}

	private void _JobEnd(bool bSingleAudience)
	{
		SPUtility.ValidateFormDigest();
		_Log("ORGLE_Job_End =>close down the job, ApplicationId={0}, CurrentTime={1}", m_ApplicationId, DateTime.Now);
		try
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = UserProfileApplication.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.Audience.AudienceCalGlobal.ORGLE_Job_End);
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@bSingleAudience", SqlDbType.Bit).Value = (bSingleAudience ? 1 : 0);
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (Exception ex)
		{
			_SQLLog(m_ApplicationId, null, Microsoft.Office.Server.Audience.AudienceCalGlobal.ERROR_FINISH, 0L, "ORGLE_Job_End encountered exception, though job has finised, but could prevents set proper Audience job status; error msg={0}, call source={1}", ex.Message, ex.Source);
		}
	}

	private void _CancelJob()
	{
		SPUtility.ValidateFormDigest();
		_Log("ORGLE_Job_End =>close down the job, ApplicationId={0}, CurrentTime={1}", m_ApplicationId, DateTime.Now);
		try
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = UserProfileApplication.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.Audience.AudienceCalGlobal.ORGLE_Job_Stop);
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (Exception ex)
		{
			_SQLLog(m_ApplicationId, null, Microsoft.Office.Server.Audience.AudienceCalGlobal.ERROR_CANCEL, 0L, "ORGLE_Job_Stop encountered exception, this prevents set properly deliver canceling audience calculation signal!! error msg={0}, call source={1}", ex.Message, ex.Source);
		}
	}

	public void CloseJob()
	{
		m_MainThreadEvent.Set();
	}

	public void _DoTheCalculation(string AudienceName, int index, ref DateTime AudienceLastStart)
	{
		SPUtility.ValidateFormDigest();
		int num = 0;
		_Log("  **({0}) _DoTheCalculation => Start Working on Audience -- ApplicationId={1}, AudienceName ={2}, CurrentTime={3}", index, m_ApplicationId, AudienceName, DateTime.Now);
		try
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = UserProfileApplication.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.Audience.AudienceCalGlobal.ORGLE_job_Lock);
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@OrgleName", SqlDbType.NVarChar, 200).Value = AudienceName;
			sqlCommand.Parameters.Add("@OrgleLock", SqlDbType.Int).Direction = ParameterDirection.Output;
			sqlCommand.CommandTimeout = Microsoft.Office.Server.Audience.AudienceCalGlobal.SQLCOMMAND_TIMEOUT;
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			num = (int)sqlCommand.Parameters["@OrgleLock"].Value;
			if (num == 1)
			{
				_SQLLog(m_ApplicationId, AudienceName, Microsoft.Office.Server.Audience.AudienceCalGlobal.ERROR_CALCULATION_LOCK, 0L, "  **({0}) _DoTheCalculation...Another process already in processing Audience={1},  cancel this audience refreshing .", index, AudienceName);
			}
		}
		catch (Exception ex)
		{
			_SQLLog(m_ApplicationId, AudienceName, Microsoft.Office.Server.Audience.AudienceCalGlobal.ERROR_CALCULATION_LOCK, 0L, "  **({0}) _DoTheCalculation...exception in lock Audience={1},error msg={2}, call source={3}, abort this Audience's calculation.", index, AudienceName, ex.Message, ex.Source);
		}
		if (num == 1)
		{
			return;
		}
		try
		{
			using SqlCommand sqlCommand2 = new SqlCommand();
			string dbSchema2;
			SqlSession profileDatabaseSqlSession2 = UserProfileApplication.GetProfileDatabaseSqlSession(PartitionID, out dbSchema2);
			sqlCommand2.CommandType = CommandType.StoredProcedure;
			sqlCommand2.SetCommandText(dbSchema2, Microsoft.Office.Server.Audience.AudienceCalGlobal.ORGLE_RunOrgleRules);
			sqlCommand2.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand2.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand2.Parameters.Add("@OrgleName", SqlDbType.NVarChar, 200).Value = AudienceName;
			sqlCommand2.Parameters.Add("@ForceRun", SqlDbType.Bit).Value = m_ForceRun;
			sqlCommand2.Parameters.Add("returnVal", SqlDbType.Int).Direction = ParameterDirection.ReturnValue;
			sqlCommand2.CommandTimeout = Microsoft.Office.Server.Audience.AudienceCalGlobal.SQLCOMMAND_TIMEOUT;
			profileDatabaseSqlSession2.ExecuteNonQuery(sqlCommand2);
			int num2 = (int)sqlCommand2.Parameters["returnVal"].Value;
			if (num2 == 1)
			{
				_LogCritical("Requested Audience, name=" + AudienceName + " doesn't not exist, no compilation for this audience. LogTime={0}", DateTime.Now);
			}
		}
		catch (Exception ex2)
		{
			_SQLLog(m_ApplicationId, AudienceName, Microsoft.Office.Server.Audience.AudienceCalGlobal.ERROR_CALCULATION_RULE, -1L, "  **({0}) _DoTheCalculation...exception in running the overal rules, Audience={1}, error msg={2}, call source={3}", index, AudienceName, ex2.Message, ex2.Source);
		}
	}

	public void _CleanUpCalculation(string AudienceName, int index)
	{
		SPUtility.ValidateFormDigest();
		_Log("   _CleanUpCalculation =>close down the job Item, SiteName={0}, Audience={1}", m_ApplicationId, AudienceName);
		try
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = UserProfileApplication.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.Audience.AudienceCalGlobal.ORGLE_job_UnLock);
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@OrgleName", SqlDbType.NVarChar, 200).Value = AudienceName;
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (Exception ex)
		{
			_SQLLog(m_ApplicationId, AudienceName, Microsoft.Office.Server.Audience.AudienceCalGlobal.ERROR_CALCULATION_ENDLOCK, 0L, "_CleanUpCalculation encountered exception, this prevents set properly deliver canceling audience calculation signal!! error msg={0}, call source={1}", ex.Message, ex.Source);
		}
	}

	internal bool _Continue()
	{
		SPUtility.ValidateFormDigest();
		bool flag = true;
		using (SqlCommand sqlCommand = new SqlCommand())
		{
			string dbSchema;
			SqlSession profileDatabaseSqlSession = UserProfileApplication.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.Audience.AudienceCalGlobal.ORGLE_Job_Continue);
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			sqlCommand.Parameters.Add("@bContinue", SqlDbType.Bit).Direction = ParameterDirection.Output;
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
			flag = (bool)sqlCommand.Parameters["@bContinue"].Value;
			if (!flag)
			{
				_LogCritical("  **Manually stop the process, will cancel the remaining calculation", "");
			}
		}
		return flag;
	}

	internal static void _LogCritical(string FormatString, params object[] Data)
	{
		if (Data == null)
		{
			ULS.SendTraceTag(1869313128u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}", string.Format(CultureInfo.InvariantCulture, FormatString));
		}
		else
		{
			ULS.SendTraceTag(1869313129u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}", string.Format(CultureInfo.InvariantCulture, FormatString, Data));
		}
	}

	internal static void _Log(string FormatString, params object[] Data)
	{
		if (Data == null)
		{
			Console.WriteLine(FormatString);
		}
		else
		{
			Console.WriteLine(string.Format(CultureInfo.InvariantCulture, FormatString, Data));
		}
		if (Data == null)
		{
			ULS.SendTraceTag(1869313130u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}", string.Format(CultureInfo.InvariantCulture, FormatString));
		}
		else
		{
			ULS.SendTraceTag(1869313139u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "{0}", string.Format(CultureInfo.InvariantCulture, FormatString, Data));
		}
	}

	internal void _SQLLog(Guid ApplicationId, string Name, int ErrorID, long OrgleQueryID, string FormatString, params object[] Data)
	{
		SPUtility.ValidateFormDigest();
		_LogCritical(FormatString, Data);
		string text = null;
		text = ((Data != null) ? string.Format(CultureInfo.InvariantCulture, FormatString, Data) : FormatString);
		try
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string dbSchema;
			SqlSession profileDatabaseSqlSession = UserProfileApplication.GetProfileDatabaseSqlSession(PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, Microsoft.Office.Server.Audience.AudienceCalGlobal.ORGLE_Job_ErrorLog);
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			if (Name == null)
			{
				Name = "";
			}
			sqlCommand.Parameters.Add("@AudienceName", SqlDbType.NVarChar, 200).Value = Name;
			sqlCommand.Parameters.Add("@ErrorID", SqlDbType.Int).Value = ErrorID;
			sqlCommand.Parameters.Add("@QueryID", SqlDbType.BigInt).Value = OrgleQueryID;
			sqlCommand.Parameters.Add("@ErrorString", SqlDbType.NVarChar, 3800).Value = text;
			profileDatabaseSqlSession.ExecuteNonQuery(sqlCommand);
		}
		catch (Exception ex)
		{
			_Log("  !!!Can't log into SQL, site={0}, exception error={1}", ApplicationId.ToString(), ex.Message);
		}
	}
}
