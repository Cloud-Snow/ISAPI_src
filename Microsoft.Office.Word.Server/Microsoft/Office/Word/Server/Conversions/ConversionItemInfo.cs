using System;
using Microsoft.Office.ConversionServices;
using Microsoft.Office.ConversionServices.Conversions;

namespace Microsoft.Office.Word.Server.Conversions;

/// <summary>Represents details for a single conversion within a conversion job.</summary>
public class ConversionItemInfo : Microsoft.Office.ConversionServices.Conversions.ConversionItemInfo
{
	/// <summary>Gets a value that describes why the conversion failed.</summary>
	/// <value>A string describing the error condition and possible remediation steps.</value>
	/// <remarks>This property is empty if the <see cref="P:Microsoft.Office.Word.Server.Conversions.ConversionItemInfo.Failed" /> property is <c>false</c>.</remarks>
	public new string ErrorMessage => base.ErrorMessage;

	/// <summary>Gets the conversion ID of this conversion.</summary>
	/// <value>A integer specifying the order in which conversions within the parent conversion job are processed.</value>
	public new Guid ConversionId => base.ConversionId;

	/// <summary>Gets the path to the input file.</summary>
	/// <value>A string specifying the full path to the input file.</value>
	/// <remarks>If the conversion was added using the <see cref="M:Microsoft.Office.Word.Server.Conversions.ConversionJob.AddFolder(Microsoft.SharePoint.SPFolder,Microsoft.SharePoint.SPFolder,System.Boolean)" /> or <see cref="M:Microsoft.Office.Word.Server.Conversions.ConversionJob.AddLibrary(Microsoft.SharePoint.SPList,Microsoft.SharePoint.SPList,System.Boolean)" /> methods, the path is constructed using the default access mapping.</remarks>
	public new string InputFile
	{
		get
		{
			return base.InputFile;
		}
		internal set
		{
			base.InputFile = value;
		}
	}

	/// <summary>Gets the path to the output file.</summary>
	/// <value>A string specifying the full path to the output file.</value>
	/// <remarks>If the conversion was added using the <see cref="M:Microsoft.Office.Word.Server.Conversions.ConversionJob.AddFolder(Microsoft.SharePoint.SPFolder,Microsoft.SharePoint.SPFolder,System.Boolean)" /> or <see cref="M:Microsoft.Office.Word.Server.Conversions.ConversionJob.AddLibrary(Microsoft.SharePoint.SPList,Microsoft.SharePoint.SPList,System.Boolean)" /> methods, the path is constructed using the default access mapping.</remarks>
	public new string OutputFile
	{
		get
		{
			return base.OutputFile;
		}
		internal set
		{
			base.OutputFile = value;
		}
	}

	/// <summary>Gets a unique error code for a failed conversion.</summary>
	/// <value>An integer specifying the unique error code.</value>
	/// <remarks>This property should be ignored if the <see cref="P:Microsoft.Office.Word.Server.Conversions.ConversionItemInfo.Failed" /> property is <c>false</c>.</remarks> 
	public new int ErrorCode
	{
		get
		{
			return base.ErrorCode;
		}
		set
		{
			base.ErrorCode = value;
		}
	}

	/// <summary>Gets a value that indicates whether the conversion of this item was canceled.</summary>
	/// <value>If <c>true</c>, the processing of this item was cancelled.</value>
	public new bool Canceled
	{
		get
		{
			return base.Canceled;
		}
		internal set
		{
			base.Canceled = value;
		}
	}

	/// <summary>Gets a value that indicates whether the conversion of this item has started.</summary>
	/// <value>If <c>true</c>, the processing of this item has not yet started (processing of the item is still pending).</value>
	public new bool NotStarted => base.NotStarted;

	/// <summary>Gets a value that indicates whether the conversion of this item is in progress.</summary>
	/// <value>If <c>true</c>, the processing of this item is currently in progress.</value>
	public new bool InProgress => base.InProgress;

	/// <summary>Gets a value that indicates whether the conversion of this item has completed successfully.</summary>
	/// <value>If <c>true</c>, the processing of this item has completed successfully.</value>
	public new bool Succeeded => base.Succeeded;

	/// <summary>Gets a value that indicates whether the conversion of this item has failed.</summary>
	/// <value>If <c>true</c>, the processing of this item has failed.</value>
	public new bool Failed => base.Failed;

	/// <summary>Gets a value that specifies when the processing of this item began.</summary>
	/// <value>A <c>DateTime</c> value specifying the local date and time when conversion of this item began.</value>
	public new DateTime? StartTime
	{
		get
		{
			return base.StartTime;
		}
		internal set
		{
			base.StartTime = value;
		}
	}

	/// <summary>Gets a value that specifies when the processing of this item completed (whether the item was converted successfully or failed).</summary>
	/// <value>A <c>DateTime</c> value specifying the local date and time when conversion of this item completed.</value>
	public new DateTime? CompleteTime
	{
		get
		{
			return base.CompleteTime;
		}
		internal set
		{
			base.CompleteTime = value;
		}
	}

	public ConversionItemInfo()
	{
	}

	internal ConversionItemInfo(Ucid ucid)
		: base(ucid)
	{
	}
}
