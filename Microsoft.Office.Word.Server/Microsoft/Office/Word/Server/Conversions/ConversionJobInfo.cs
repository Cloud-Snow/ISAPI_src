using System;
using Microsoft.Office.ConversionServices;
using Microsoft.Office.ConversionServices.Conversions;

namespace Microsoft.Office.Word.Server.Conversions;

/// <summary>Represents details for a single conversion job.</summary>
public class ConversionJobInfo : Microsoft.Office.ConversionServices.Conversions.ConversionJobInfo
{
	/// <summary>Gets a value that specifies the unique ID corresponding to the current conversion job.</summary>
	/// <value>A Guid value specifying the unique ID for the job.</value>
	public new Guid JobId => base.JobId;

	/// <summary>Gets a value that specifies when the job was submitted.</summary>
	/// <value>A DateTime value specifying the local date and time when the job was submitted.</value>
	public new DateTime SubmittedTime => base.SubmittedTime;

	/// <summary>Gets a value that indicates whether the conversion job was cancelled.</summary>
	/// <value>If <c>true</c>, the processing of this job was cancelled.</value>
	public new bool Canceled => base.Canceled;

	/// <summary>Gets a value that specifies when the job was cancelled.</summary>
	/// <value>A DateTime value specifying the local date and time when the job was canceled. If it was not canceled, returns <c>null</c>.</value>
	public new DateTime CancelTime => base.CancelTime;

	/// <summary>Gets a value that specifies whether the job is partially submitted. Partially submitted conversion jobs are not processed until complete.</summary>
	/// <value>If <c>true</c>, the job is currently being submitted, or encountered an error before it was fully submitted.</value>
	public new bool PartiallySubmitted => base.PartiallySubmitted;

	/// <summary>Gets a value that specifies the friendly name for the current conversion job.</summary>
	/// <value>A string value specifying the name for the job.</value>
	public new string Name => base.Name;

	internal ConversionJobInfo(Ucid ucid, DateTime createTime, DateTime? cancelTime, bool submitted, string name)
		: base(ucid, createTime, cancelTime, submitted, name)
	{
	}
}
