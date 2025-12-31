using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Internal.Resources;

namespace Microsoft.Office.Server.UserProfiles;

internal class ProfileEnumerator<T> : IEnumerator where T : ProfileManagerBase
{
	private T m_profileManager;

	private Queue m_profileManagerQueue;

	private long m_nCurrentRecordId;

	private int m_nPageSize = 10;

	private bool m_bMoreItemsExist;

	private bool listAllNonDeleted;

	private bool? deltaImport = null;

	private object upCurrent;

	public object Current => upCurrent;

	public ProfileEnumerator(T profileManager, bool listAllNonDeleted, bool? deltaImport)
	{
		m_profileManager = profileManager;
		m_profileManagerQueue = new Queue();
		m_nCurrentRecordId = 0L;
		m_bMoreItemsExist = true;
		this.listAllNonDeleted = listAllNonDeleted;
		this.deltaImport = deltaImport;
	}

	public ProfileEnumerator(T profileManager)
		: this(profileManager, listAllNonDeleted: false, (bool?)null)
	{
	}

	internal ProfileEnumerator(T profileManager, long recordId, int pageSize)
		: this(profileManager)
	{
		m_nCurrentRecordId = recordId;
		m_nPageSize = pageSize;
	}

	public bool MoveNext()
	{
		while (m_profileManagerQueue.Count == 0 && m_bMoreItemsExist)
		{
			PopulateQueue();
		}
		if (m_profileManagerQueue.Count > 0)
		{
			upCurrent = m_profileManagerQueue.Dequeue();
			return true;
		}
		return false;
	}

	public void Reset()
	{
		m_profileManagerQueue.Clear();
		m_nCurrentRecordId = 0L;
		m_bMoreItemsExist = true;
	}

	private void PopulateQueue()
	{
		checked
		{
			using SqlCommand sqlCommand = new SqlCommand();
			string text = null;
			if (m_profileManager is UserProfileManager)
			{
				text = "profile_EnumUsers";
			}
			else
			{
				if (!(m_profileManager is OrganizationProfileManager) && !(m_profileManager is MemberGroupManager))
				{
					throw new UserProfileException(StringResourceManager.GetString("ProfileTypeUnknownError"));
				}
				text = "profile_EnumProfiles";
			}
			string dbSchema;
			SqlSession profileDatabaseSqlSession = m_profileManager.UserProfileApplicationProxy.GetProfileDatabaseSqlSession(m_profileManager.PartitionID, out dbSchema);
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.SetCommandText(dbSchema, text);
			sqlCommand.Parameters.Add("@partitionID", SqlDbType.UniqueIdentifier).Value = m_profileManager.PartitionID;
			sqlCommand.Parameters.Add("@correlationId", SqlDbType.UniqueIdentifier).Value = ULS.CorrelationGet();
			if (m_profileManager is OrganizationProfileManager)
			{
				sqlCommand.Parameters.Add(new SqlParameter("@ProfileTypeId", 2));
			}
			else if (m_profileManager is MemberGroupManager)
			{
				sqlCommand.Parameters.Add(new SqlParameter("@ProfileTypeId", 3));
			}
			sqlCommand.Parameters.Add(new SqlParameter("@BeginID", m_nCurrentRecordId));
			sqlCommand.Parameters.Add(new SqlParameter("@EndID", m_nCurrentRecordId + m_nPageSize));
			m_nCurrentRecordId += m_nPageSize + 1;
			if (listAllNonDeleted && deltaImport.HasValue)
			{
				sqlCommand.Parameters.Add("@DeltaImport", SqlDbType.Bit).Value = deltaImport.Value;
			}
			SqlParameter sqlParameter = sqlCommand.Parameters.Add("@MINID", SqlDbType.BigInt);
			sqlParameter.Direction = ParameterDirection.Output;
			SqlParameter sqlParameter2 = sqlCommand.Parameters.Add("@MAXID", SqlDbType.BigInt);
			sqlParameter2.Direction = ParameterDirection.Output;
			IList list = null;
			bool flag = false;
			int ordinal = 0;
			try
			{
				using SqlDataReader sqlDataReader = profileDatabaseSqlSession.ExecuteReader(sqlCommand);
				if (m_profileManager is UserProfileManager)
				{
					flag = true;
					if (listAllNonDeleted)
					{
						list = new List<long>();
						ordinal = sqlDataReader.GetOrdinal("RecordID");
					}
					else
					{
						list = new List<Guid>();
						ordinal = sqlDataReader.GetOrdinal("UserID");
					}
				}
				while (sqlDataReader.Read())
				{
					m_bMoreItemsExist = true;
					if (flag)
					{
						list.Add(sqlDataReader[ordinal]);
						continue;
					}
					if (m_profileManager is OrganizationProfileManager || m_profileManager is MemberGroupManager)
					{
						try
						{
							Queue profileManagerQueue = m_profileManagerQueue;
							ref T profileManager = ref m_profileManager;
							long recordId = (long)sqlDataReader["RecordID"];
							profileManagerQueue.Enqueue(profileManager.GetProfile(recordId));
						}
						catch (OrganizationNotFoundException)
						{
						}
						continue;
					}
					throw new UserProfileException(StringResourceManager.GetString("ProfileTypeUnknownError"));
				}
			}
			catch (SqlException ex2)
			{
				ULS.SendTraceTag(1869052280u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileEnumerator.PopulateQueue() Exception: {0}", ex2);
				if (m_profileManager is UserProfileManager)
				{
					throw new UserProfileException(StringResourceManager.GetString("Exception_UserProfileManager_cs19"));
				}
				throw new UserProfileException(StringResourceManager.GetString("Exception_OrganizationProfileManager_cs03"));
			}
			if (flag && list != null && list.Count > 0)
			{
				PopulateUserProfileQueue(list);
			}
			if (sqlParameter.Value == DBNull.Value || sqlParameter2.Value == DBNull.Value)
			{
				m_bMoreItemsExist = false;
			}
			else if (sqlParameter.Value != null && sqlParameter2.Value != null)
			{
				if (m_nCurrentRecordId < (long)sqlParameter.Value)
				{
					m_nCurrentRecordId = (long)sqlParameter.Value;
				}
				if (m_nCurrentRecordId > (long)sqlParameter2.Value)
				{
					m_bMoreItemsExist = false;
				}
			}
		}
	}

	private void PopulateUserProfileQueue(IList userSearchList)
	{
		List<UserProfile> list = null;
		long lFailedCount = 0L;
		if (listAllNonDeleted)
		{
			List<long> recordIdList = userSearchList as List<long>;
			list = Microsoft.Office.Server.UserProfiles.UserProfileCache.GetBulkUserProfiles(m_profileManager as UserProfileManager, recordIdList, includeNullsForUnresolvableUsers: false, ref lFailedCount);
		}
		else
		{
			List<Guid> userIdList = userSearchList as List<Guid>;
			list = Microsoft.Office.Server.UserProfiles.UserProfileCache.GetBulkUserProfiles(m_profileManager as UserProfileManager, userIdList, includeNullsForUnresolvableUsers: false, ref lFailedCount);
		}
		if (list == null)
		{
			ULS.SendTraceTag(1697999734u, ULSCat.msoulscat_SPS_UserProfiles, ULSTraceLevel.High, "ProfileEnumerator.PopulateQueue() User Profile List unexpectedly NULL");
			return;
		}
		foreach (UserProfile item in list)
		{
			if (item != null)
			{
				m_profileManagerQueue.Enqueue(item);
			}
		}
	}
}
