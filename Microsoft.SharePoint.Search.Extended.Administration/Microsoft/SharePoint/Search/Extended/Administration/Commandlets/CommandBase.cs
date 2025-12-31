using System;
using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Common;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets;

internal abstract class CommandBase : PSCmdlet, IDisposable
{
	public const string CMDLET_PREFIX = "FASTSearch";

	public const string SNAPIN_NAME = "Administration.Powershell";

	public const string FORCE = "Force";

	protected abstract void BeginProcessingInternal();

	protected abstract void ProcessRecordInternal();

	protected abstract void EndProcessingInternal();

	protected abstract void StopProcessingInternal();

	protected override void BeginProcessing()
	{
		WriteDebug("BeginProcessing on command base start");
		Execute(BeginProcessingInternal);
		WriteDebug("BeginProcessing on command base done");
	}

	protected override void ProcessRecord()
	{
		WriteDebug("ProcessRecord on command base start");
		Execute(ProcessRecordInternal);
		WriteDebug("ProcessRecord on command base done");
	}

	protected override void EndProcessing()
	{
		WriteDebug("EndProcessing on command base start");
		Execute(EndProcessingInternal);
		WriteDebug("EndProcessing on command base done");
	}

	protected override void StopProcessing()
	{
		Execute(StopProcessingInternal);
		base.StopProcessing();
	}

	private void Execute(Action target)
	{
		try
		{
			target();
		}
		catch (Exception ex)
		{
			string errorId = ((ex is AdminException) ? (((AdminException)ex).ErrorCode + ": " + ex.Message) : ErrorCodeRes.UnKnownError);
			WriteVerbose(ex.ToString());
			ThrowTerminatingError(new ErrorRecord(ex, errorId, ErrorCategory.OperationStopped, null));
		}
	}

	public void Dispose()
	{
		GC.SuppressFinalize(this);
	}
}
