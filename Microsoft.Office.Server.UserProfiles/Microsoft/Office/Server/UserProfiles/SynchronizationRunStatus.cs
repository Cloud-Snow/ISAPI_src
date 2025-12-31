using System;
using System.Runtime.InteropServices;
using System.Security.Permissions;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Contains summary information about the status of one run of a user profile synchronization job.</summary>
[Guid("24CE917C-FF69-464f-AFBC-F9C64EDAA6C6")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SynchronizationRunStatus : SPAutoSerializingObject
{
	[Persisted]
	internal int stage;

	[Persisted]
	internal DateTime beginTime;

	[Persisted]
	internal DateTime endTime;

	[Persisted]
	internal int adds;

	[Persisted]
	internal int updates;

	[Persisted]
	internal int deletes;

	[Persisted]
	internal int nochanges;

	[Persisted]
	internal int failures;

	[Persisted]
	internal string lastFailure;

	[Persisted]
	internal string connName;

	[Persisted]
	internal int state;

	[Persisted]
	internal int runNumber;

	public SynchronizationStage Stage => (SynchronizationStage)stage;

	public string ConnectionName => connName;

	public DateTime BeginTime => beginTime;

	public DateTime EndTime => endTime;

	public int Adds => adds;

	public int NoChanges => nochanges;

	public int Updates => updates;

	public int Deletes => deletes;

	public int Failures => failures;

	public string LastFailure => lastFailure;

	public SynchronizationState State => (SynchronizationState)state;

	public SynchronizationRunStatus()
	{
	}

	internal SynchronizationRunStatus(SynchronizationStage stage, string connName)
	{
		this.stage = (int)stage;
		this.connName = connName;
		beginTime = DateTime.UtcNow;
		endTime = DateTime.MaxValue;
		adds = (updates = (deletes = (nochanges = (failures = -1))));
		state = 1;
	}
}
