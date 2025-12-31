using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Contains summary information about user profile imports.</summary>
[Guid("24CE917C-FF69-464f-AFBC-F9C64EDAA6C6")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class SynchronizationStatus : IEnumerable<SynchronizationRunStatus>, IEnumerable
{
	private IList<SynchronizationRunStatus> statusList;

	public DateTime? LastOverallStartTime
	{
		get
		{
			using (IEnumerator<SynchronizationRunStatus> enumerator = statusList.GetEnumerator())
			{
				if (enumerator.MoveNext())
				{
					SynchronizationRunStatus current = enumerator.Current;
					return current.BeginTime;
				}
			}
			return null;
		}
	}

	public DateTime? LastOverallEndTime
	{
		get
		{
			DateTime? dateTime = null;
			foreach (SynchronizationRunStatus status in statusList)
			{
				if (status.State == SynchronizationState.Running)
				{
					return null;
				}
				DateTime endTime = status.EndTime;
				if (dateTime.HasValue)
				{
					DateTime value = endTime;
					DateTime? dateTime2 = dateTime;
					if (!(value > dateTime2))
					{
						continue;
					}
				}
				dateTime = endTime;
			}
			return dateTime;
		}
	}

	public int OverallSuccesses
	{
		get
		{
			int num = 0;
			checked
			{
				foreach (SynchronizationRunStatus status in statusList)
				{
					int num2 = status.Adds + status.Updates + status.Deletes + status.NoChanges;
					if (num2 > 0)
					{
						num += num2;
					}
				}
				return num;
			}
		}
	}

	public int OverallFailures
	{
		get
		{
			int num = 0;
			foreach (SynchronizationRunStatus status in statusList)
			{
				if (status.Failures > 0)
				{
					num = checked(num + status.Failures);
				}
			}
			return num;
		}
	}

	public SynchronizationState State
	{
		get
		{
			IDictionary<string, SynchronizationState> dictionary = null;
			foreach (SynchronizationRunStatus status in statusList)
			{
				if (status.State == SynchronizationState.Running)
				{
					return SynchronizationState.Running;
				}
				if (status.State == SynchronizationState.Error || status.State == SynchronizationState.Canceled)
				{
					if (dictionary == null)
					{
						dictionary = new Dictionary<string, SynchronizationState>();
					}
					dictionary[string.Format(CultureInfo.InvariantCulture, "{0}:{1}", new object[2] { status.Stage, status.ConnectionName })] = status.State;
				}
				else
				{
					dictionary?.Remove(string.Format(CultureInfo.InvariantCulture, "{0}:{1}", new object[2] { status.Stage, status.ConnectionName }));
				}
			}
			if (dictionary == null || dictionary.Count == 0)
			{
				return SynchronizationState.Idle;
			}
			foreach (SynchronizationState value in dictionary.Values)
			{
				if (value == SynchronizationState.Error)
				{
					return value;
				}
			}
			return SynchronizationState.Canceled;
		}
	}

	internal SynchronizationStatus(IList<SynchronizationRunStatus> statusList)
	{
		lock (statusList)
		{
			this.statusList = new List<SynchronizationRunStatus>(statusList);
		}
	}

	internal static SynchronizationState ComputeStringState(string status)
	{
		switch (status)
		{
		case "success":
		case "completed-no-objects":
		case "completed-transient-objects":
		case "completed-warnings":
		case "completed-discovery-errors":
		case "completed-export-errors":
		case "completed-sync-errors":
			return SynchronizationState.Idle;
		case "in-progress":
		case "completing-obsoletion":
		case "completing-referential-updates":
			return SynchronizationState.Running;
		case "stopped-user-termination-from-wmi-or-ui":
			return SynchronizationState.Canceled;
		default:
			return SynchronizationState.Error;
		}
	}

	/// <param name="currentStage"></param>
	public SynchronizationState GetCurrentSynchronizationState(SynchronizationStage currentStage)
	{
		IDictionary<string, SynchronizationState> dictionary = null;
		foreach (SynchronizationRunStatus status in statusList)
		{
			if (status.Stage != currentStage)
			{
				continue;
			}
			if (status.State == SynchronizationState.Running)
			{
				return SynchronizationState.Running;
			}
			if (status.State == SynchronizationState.Error || status.State == SynchronizationState.Canceled)
			{
				if (dictionary == null)
				{
					dictionary = new Dictionary<string, SynchronizationState>();
				}
				dictionary[status.ConnectionName] = status.State;
			}
			else
			{
				dictionary?.Remove(status.ConnectionName);
			}
		}
		if (dictionary == null || dictionary.Count == 0)
		{
			return SynchronizationState.Idle;
		}
		foreach (SynchronizationState value in dictionary.Values)
		{
			if (value == SynchronizationState.Error)
			{
				return value;
			}
		}
		return SynchronizationState.Canceled;
	}

	/// <param name="stage"></param>
	public SynchronizationRunStatus GetStatus(SynchronizationStage stage)
	{
		SynchronizationRunStatus result = null;
		foreach (SynchronizationRunStatus status in statusList)
		{
			if (status.Stage == stage)
			{
				result = status;
			}
		}
		return result;
	}

	IEnumerator<SynchronizationRunStatus> IEnumerable<SynchronizationRunStatus>.GetEnumerator()
	{
		foreach (SynchronizationRunStatus status in statusList)
		{
			yield return status;
		}
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		foreach (SynchronizationRunStatus status in statusList)
		{
			yield return status;
		}
	}
}
