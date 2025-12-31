using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Query;

[DataContract(Namespace = "http://www.microsoft.com/sharepoint/search/KnownTypes/2008/08")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class TraceInformation
{
	private TimeSpan _TimeTaken = default(TimeSpan);

	private string _Component = string.Empty;

	private DateTime _TraceTime = DateTime.Now;

	private TraceType _TraceType;

	/// <returns>Returns 
	/// <see cref="T:System.TimeSpan" />
	/// .</returns>
	[DataMember]
	public TimeSpan TimeTaken
	{
		get
		{
			return _TimeTaken;
		}
		set
		{
			_TimeTaken = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	[DataMember]
	public string Component
	{
		get
		{
			return _Component;
		}
		set
		{
			_Component = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.DateTime" />
	/// .</returns>
	[DataMember]
	public DateTime TraceTime
	{
		get
		{
			return _TraceTime;
		}
		set
		{
			_TraceTime = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:Microsoft.Office.Server.Search.Query.TraceType" />
	/// .</returns>
	[DataMember]
	public TraceType TraceType
	{
		get
		{
			return _TraceType;
		}
		set
		{
			_TraceType = value;
		}
	}

	public TraceInformation()
	{
	}

	/// <param name="component"></param>
	/// <param name="timeTaken"></param>
	/// <param name="traceTime"></param>
	/// <param name="traceType"></param>
	public TraceInformation(string component, TimeSpan timeTaken, DateTime traceTime, TraceType traceType)
	{
		_Component = component;
		_TimeTaken = timeTaken;
		_TraceTime = traceTime;
		_TraceType = traceType;
	}

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public override string ToString()
	{
		return $"{TraceTime:MM/dd/yyyy hh:mm:ss.fff}\t{Component}\t{TimeTaken.TotalMilliseconds:0.000}";
	}
}
