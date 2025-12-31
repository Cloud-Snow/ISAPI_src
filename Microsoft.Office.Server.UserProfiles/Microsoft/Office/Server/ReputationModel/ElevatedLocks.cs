using System;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;

namespace Microsoft.Office.Server.ReputationModel;

internal static class ElevatedLocks
{
	private static object dictionaryLock = new object();

	private static Dictionary<string, Microsoft.Office.Server.ReputationModel.NGenKeyValuePair<object, int>> locks = new Dictionary<string, Microsoft.Office.Server.ReputationModel.NGenKeyValuePair<object, int>>();

	public static object GetLock(string lockIndex)
	{
		object obj = null;
		Microsoft.Office.Server.ReputationModel.NGenKeyValuePair<object, int> value;
		lock (dictionaryLock)
		{
			if (!locks.TryGetValue(lockIndex, out value))
			{
				value = new Microsoft.Office.Server.ReputationModel.NGenKeyValuePair<object, int>(new object(), 1);
				locks.Add(lockIndex, value);
			}
			else
			{
				locks[lockIndex] = new Microsoft.Office.Server.ReputationModel.NGenKeyValuePair<object, int>(value.Key, checked(value.Value + 1));
			}
		}
		return value.Key;
	}

	public static void ReleaseLock(string lockIndex)
	{
		lock (dictionaryLock)
		{
			if (locks.TryGetValue(lockIndex, out var value))
			{
				int num = checked(value.Value - 1);
				if (num > 0)
				{
					locks[lockIndex] = new Microsoft.Office.Server.ReputationModel.NGenKeyValuePair<object, int>(value.Key, num);
				}
				else
				{
					locks.Remove(lockIndex);
				}
			}
			else
			{
				ULS.SendTraceTag(893004u, ULSCat.msoulscat_SPS_Communities, ULSTraceLevel.Unexpected, "ElevatedLocks.ReleaseLock: releasing inexisted lock for lockIndex=" + lockIndex);
			}
		}
	}

	public static string GetLockIndexHelper(SPList list)
	{
		return GetLockIndexHelper(list.ID.ToString("B", CultureInfo.InvariantCulture));
	}

	public static string GetLockIndexHelper(string listId)
	{
		return listId.Length.ToString(CultureInfo.InvariantCulture) + ":" + listId + "-";
	}

	public static string GetLockIndexHelper(SPListItem listItem)
	{
		return GetLockIndexHelper(listItem.ParentList.ID, listItem.ID);
	}

	public static string GetLockIndexHelper(Guid listId, int itemId)
	{
		return GetLockIndexHelper(listId.ToString("B", CultureInfo.InvariantCulture), itemId.ToString(CultureInfo.InvariantCulture));
	}

	public static string GetLockIndexHelper(string listId, string listItemId)
	{
		return listId.Length.ToString(CultureInfo.InvariantCulture) + ":" + listId + "-" + listItemId.Length.ToString(CultureInfo.InvariantCulture) + ":" + listItemId;
	}
}
