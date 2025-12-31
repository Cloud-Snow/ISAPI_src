using System;
using System.Data;
using System.Linq;
using Microsoft.Ceres.ContentEngine.Services.ContentPush;

namespace Microsoft.Office.Server.Search.Analytics.ContentPushStore;

internal class StatusStoreLayer
{
	private Microsoft.Office.Server.Search.Analytics.ContentPushStore.ContentPushStore cps;

	internal StatusStoreLayer(Microsoft.Office.Server.Search.Analytics.ContentPushStore.ContentPushStore cps)
	{
		this.cps = cps;
	}

	public void Update(long id, int status)
	{
		Microsoft.Office.Server.Search.Analytics.ContentPushStore.ShadowSqlParameter[] parameters = new Microsoft.Office.Server.Search.Analytics.ContentPushStore.ShadowSqlParameter[2]
		{
			new Microsoft.Office.Server.Search.Analytics.ContentPushStore.ShadowSqlParameter("@InternalId", SqlDbType.BigInt, id),
			new Microsoft.Office.Server.Search.Analytics.ContentPushStore.ShadowSqlParameter("@Status", SqlDbType.SmallInt, status)
		};
		foreach (object[] item in cps.SafeExecuteSproc("proc_MSS_CPUpdateStatus_v2", "MSSCPStatus_v1", null, parameters))
		{
			_ = item;
		}
	}

	public void Error(long id, int errorId, string error)
	{
		Microsoft.Office.Server.Search.Analytics.ContentPushStore.ShadowSqlParameter[] parameters = new Microsoft.Office.Server.Search.Analytics.ContentPushStore.ShadowSqlParameter[4]
		{
			new Microsoft.Office.Server.Search.Analytics.ContentPushStore.ShadowSqlParameter("@InternalId", SqlDbType.BigInt, id),
			new Microsoft.Office.Server.Search.Analytics.ContentPushStore.ShadowSqlParameter("@Status", SqlDbType.SmallInt, 0),
			new Microsoft.Office.Server.Search.Analytics.ContentPushStore.ShadowSqlParameter("@ErrorCode", SqlDbType.SmallInt, errorId),
			new Microsoft.Office.Server.Search.Analytics.ContentPushStore.ShadowSqlParameter("@ErrorMessage", SqlDbType.NVarChar, error)
		};
		foreach (object[] item in cps.SafeExecuteSproc("proc_MSS_CPUpdateStatusError_v2", "MSSCPStatus_v1", null, parameters))
		{
			_ = item;
		}
	}

	public void Create(long id)
	{
		Microsoft.Office.Server.Search.Analytics.ContentPushStore.ShadowSqlParameter shadowSqlParameter = new Microsoft.Office.Server.Search.Analytics.ContentPushStore.ShadowSqlParameter("@InternalId", SqlDbType.BigInt, id);
		foreach (object[] item in cps.SafeExecuteSproc("proc_MSS_CPCreateStatus_v2", "MSSCPStatus_v1", null, shadowSqlParameter))
		{
			_ = item;
		}
	}

	public void Create(long[] ids)
	{
		DataTable dataTable = new DataTable("MSSCP_StatusItem_Type_v1");
		dataTable.Columns.Add("InternalId", typeof(long));
		foreach (long num in ids)
		{
			dataTable.Rows.Add(num);
		}
		Microsoft.Office.Server.Search.Analytics.ContentPushStore.ShadowSqlParameter shadowSqlParameter = new Microsoft.Office.Server.Search.Analytics.ContentPushStore.ShadowSqlParameter("@InternalIds", SqlDbType.Structured, dataTable, "MSSCP_StatusItem_Type_v1");
		foreach (object[] item in cps.SafeExecuteSproc("proc_MSS_CPCreateStatusBatch_v2", "MSSCPStatus_v1", "MSSCP_StatusItem_Type_v1", shadowSqlParameter))
		{
			_ = item;
		}
	}

	public Status Get(long id)
	{
		Microsoft.Office.Server.Search.Analytics.ContentPushStore.ShadowSqlParameter shadowSqlParameter = new Microsoft.Office.Server.Search.Analytics.ContentPushStore.ShadowSqlParameter("@InternalId", SqlDbType.BigInt, id);
		object[] array = cps.SafeExecuteSproc("proc_MSS_CPGetStatus_v2", "MSSCPStatus_v1", null, shadowSqlParameter).SingleOrDefault();
		if (array == null)
		{
			return new Status();
		}
		long? num = array[0] as long?;
		short? num2 = array[1] as short?;
		int? num3 = array[2] as int?;
		string errorMessage = array[3] as string;
		DateTime? dateTime = array[4] as DateTime?;
		DateTime? dateTime2 = array[5] as DateTime?;
		Status status = new Status();
		status.Identifier = (num.HasValue ? num.Value : (-1));
		status.State = (State)(num2.HasValue ? num2.Value : 0);
		status.Created = (dateTime2.HasValue ? dateTime2.Value : DateTime.MinValue);
		status.LastChanged = (dateTime.HasValue ? dateTime.Value : DateTime.MinValue);
		status.ErrorCode = (num3.HasValue ? num3.Value : 0);
		status.ErrorMessage = errorMessage;
		return status;
	}

	public Status[] Get(long[] ids)
	{
		Status[] array = new Status[ids.Length];
		DataTable dataTable = new DataTable("MSSCP_StatusItem_Type_v1");
		dataTable.Columns.Add("InternalId", typeof(long));
		foreach (long num in ids)
		{
			dataTable.Rows.Add(num);
		}
		Microsoft.Office.Server.Search.Analytics.ContentPushStore.ShadowSqlParameter shadowSqlParameter = new Microsoft.Office.Server.Search.Analytics.ContentPushStore.ShadowSqlParameter("@InternalIds", SqlDbType.Structured, dataTable, "MSSCP_StatusItem_Type_v1");
		int num2 = 0;
		foreach (object[] item in cps.SafeExecuteSproc("proc_MSS_CPGetStatusBatch_v2", "MSSCPStatus_v1", "MSSCP_StatusItem_Type_v1", shadowSqlParameter))
		{
			long? num3 = item[0] as long?;
			short? num4 = item[1] as short?;
			int? num5 = item[2] as int?;
			string errorMessage = item[3] as string;
			DateTime? dateTime = item[4] as DateTime?;
			DateTime? dateTime2 = item[5] as DateTime?;
			Status status = new Status();
			status.Identifier = (num3.HasValue ? num3.Value : (-1));
			status.State = (State)(num4.HasValue ? num4.Value : 0);
			status.Created = (dateTime2.HasValue ? dateTime2.Value : DateTime.MinValue);
			status.LastChanged = (dateTime.HasValue ? dateTime.Value : DateTime.MinValue);
			status.ErrorCode = (num5.HasValue ? num5.Value : 0);
			status.ErrorMessage = errorMessage;
			Status status2 = status;
			array[num2++] = status2;
		}
		return array;
	}

	public void Remove(long id)
	{
		Microsoft.Office.Server.Search.Analytics.ContentPushStore.ShadowSqlParameter shadowSqlParameter = new Microsoft.Office.Server.Search.Analytics.ContentPushStore.ShadowSqlParameter("@InternalId", SqlDbType.BigInt, id);
		foreach (object[] item in cps.SafeExecuteSproc("proc_MSS_CPRemoveStatus_v2", "MSSCPStatus_v1", null, shadowSqlParameter))
		{
			_ = item;
		}
	}
}
