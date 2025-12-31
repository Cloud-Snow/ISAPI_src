using System;
using System.Collections.Generic;
using System.Data;
using System.Data.SqlClient;
using Microsoft.Office.Server.Data;
using Microsoft.Office.Server.Diagnostics;

namespace Microsoft.Office.Server.Search.Administration;

internal sealed class PartitionMoveStateAccessor
{
	public static readonly int PersistFailureRetrySleepIntervalInMillis = 2000;

	private SearchServiceApplication ssa;

	public PartitionMoveStateAccessor(SearchServiceApplication ssa)
	{
		if (ssa == null)
		{
			throw new ArgumentNullException("ssa");
		}
		this.ssa = ssa.Clone() as SearchServiceApplication;
		if (this.ssa == null)
		{
			throw new InvalidOperationException("Cloned search service application was null.");
		}
	}

	public List<Microsoft.Office.Server.Search.Administration.PartitionMove> GetPartitionMoveStates()
	{
		string cmdText = "proc_MSS_GetPartitionMoveStates";
		List<Microsoft.Office.Server.Search.Administration.PartitionMove> list = new List<Microsoft.Office.Server.Search.Administration.PartitionMove>();
		using (SqlCommand sqlCommand = new SqlCommand(cmdText))
		{
			sqlCommand.CommandType = CommandType.StoredProcedure;
			sqlCommand.Parameters.Add("@SSAID", SqlDbType.UniqueIdentifier).Value = ssa.Id;
			using SqlDataReader sqlDataReader = GetAdminSqlSession().ExecuteReader(sqlCommand);
			while (sqlDataReader.Read())
			{
				Guid guid = sqlDataReader.GetGuid(0);
				Guid guid2 = sqlDataReader.GetGuid(1);
				Guid guid3 = sqlDataReader.GetGuid(2);
				int @int = sqlDataReader.GetInt32(3);
				int int2 = sqlDataReader.GetInt32(4);
				Microsoft.Office.Server.Search.Administration.PartitionLocation int3 = (Microsoft.Office.Server.Search.Administration.PartitionLocation)sqlDataReader.GetInt32(5);
				Microsoft.Office.Server.Search.Administration.WorkItemType int4 = (Microsoft.Office.Server.Search.Administration.WorkItemType)sqlDataReader.GetInt32(6);
				Microsoft.Office.Server.Search.Administration.WorkItemState int5 = (Microsoft.Office.Server.Search.Administration.WorkItemState)sqlDataReader.GetInt32(7);
				int int6 = sqlDataReader.GetInt32(8);
				TimeSpan timeSpan = sqlDataReader.GetTimeSpan(9);
				DateTime dateTime = sqlDataReader.GetDateTime(10);
				int int7 = sqlDataReader.GetInt32(11);
				string message = sqlDataReader.GetString(12);
				Microsoft.Office.Server.Search.Administration.PartitionMove partitionMove = new Microsoft.Office.Server.Search.Administration.PartitionMove(guid, @int, int2, guid2, guid3);
				partitionMove.Location = int3;
				partitionMove.CurrentWorkItemType = int4;
				partitionMove.CurrentWorkItemStatus.State = int5;
				partitionMove.CurrentWorkItemStatus.PercentProgress = int6;
				partitionMove.CurrentWorkItemStatus.TimeToCompletion = timeSpan;
				partitionMove.CurrentWorkItemStatus.LastUpdateTime = dateTime;
				partitionMove.CurrentWorkItemStatus.AttemptNumber = int7;
				partitionMove.CurrentWorkItemStatus.Message = message;
				list.Add(partitionMove);
			}
		}
		list.Sort(Microsoft.Office.Server.Search.Administration.PartitionMove.DocumentCountDescComparer);
		return list;
	}

	public void SetPartitionMoveState(Microsoft.Office.Server.Search.Administration.PartitionMove move)
	{
		string cmdText = "proc_MSS_SetPartitionMoveState";
		ULS.SendTraceTag(921668u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "PartitionMover.WritePartitionMovesToPersistentStorage:  Writing task SSA {0} SourceDBID {1} DestinationDBID {2} PartitionID {3} DocumentCount {4}", move.SSAID, move.SourceDatabaseID, move.DestinationDatabaseID, move.PartitionID, move.DocumentCount);
		using SqlCommand sqlCommand = new SqlCommand(cmdText);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@SSAID", SqlDbType.UniqueIdentifier).Value = move.SSAID;
		sqlCommand.Parameters.Add("@SourceDatabaseID", SqlDbType.UniqueIdentifier).Value = move.SourceDatabaseID;
		sqlCommand.Parameters.Add("@DestinationDatabaseID", SqlDbType.UniqueIdentifier).Value = move.DestinationDatabaseID;
		sqlCommand.Parameters.Add("@PartitionID", SqlDbType.Int).Value = move.PartitionID;
		sqlCommand.Parameters.Add("@DocumentCount", SqlDbType.Int).Value = move.DocumentCount;
		sqlCommand.Parameters.Add("@PartitionLocation", SqlDbType.Int).Value = move.Location;
		sqlCommand.Parameters.Add("@CurrentWorkItemType", SqlDbType.Int).Value = move.CurrentWorkItemType;
		sqlCommand.Parameters.Add("@CurrentWorkItemState", SqlDbType.Int).Value = move.CurrentWorkItemStatus.State;
		sqlCommand.Parameters.Add("@PercentProgress", SqlDbType.Int).Value = move.CurrentWorkItemStatus.PercentProgress;
		sqlCommand.Parameters.Add("@TimeToCompletion", SqlDbType.Time).Value = move.CurrentWorkItemStatus.TimeToCompletion;
		sqlCommand.Parameters.Add("@LastUpdateTime", SqlDbType.DateTime).Value = move.CurrentWorkItemStatus.LastUpdateTime;
		sqlCommand.Parameters.Add("@AttemptNumber", SqlDbType.Int).Value = move.CurrentWorkItemStatus.AttemptNumber;
		sqlCommand.Parameters.Add("@StatusMessage", SqlDbType.NVarChar).Value = move.CurrentWorkItemStatus.Message;
		GetAdminSqlSession().ExecuteNonQuery(sqlCommand);
	}

	public void SetPartitionMoveStates(IList<Microsoft.Office.Server.Search.Administration.PartitionMove> moveList)
	{
		foreach (Microsoft.Office.Server.Search.Administration.PartitionMove move in moveList)
		{
			SetPartitionMoveState(move);
		}
	}

	public void ClearPartitionMoveState()
	{
		string cmdText = "proc_MSS_ClearPartitionMoveStates";
		ULS.SendTraceTag(921669u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.Verbose, "PartitionMover.ClearPartitionMoveJob:  Clearing all state for SSA {0}", ssa.Id);
		using SqlCommand sqlCommand = new SqlCommand(cmdText);
		sqlCommand.CommandType = CommandType.StoredProcedure;
		sqlCommand.Parameters.Add("@SSAID", SqlDbType.UniqueIdentifier).Value = ssa.Id;
		GetAdminSqlSession().ExecuteNonQuery(sqlCommand);
	}

	private SqlSession GetAdminSqlSession()
	{
		return ssa.SearchAdminDatabase.SqlSession;
	}
}
