using System;
using System.Collections.Generic;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Search.Query;

[DataContract(Namespace = "http://www.microsoft.com/sharepoint/search/KnownTypes/2008/08")]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class TraceSummary
{
	private Guid _Id;

	private Guid _CorrelationId;

	private string _Title;

	private double _InclusiveTime;

	private double _ExclusiveTime;

	private List<TraceInformation> _Traces;

	/// <returns>Returns 
	/// <see cref="T:System.Guid" />
	/// .</returns>
	[DataMember]
	public Guid ID
	{
		get
		{
			return _Id;
		}
		set
		{
			_Id = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.Guid" />
	/// .</returns>
	[DataMember]
	public Guid CorrelationId
	{
		get
		{
			return _CorrelationId;
		}
		set
		{
			_CorrelationId = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	[DataMember]
	public string Title
	{
		get
		{
			return _Title;
		}
		set
		{
			_Title = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.Double" />
	/// .</returns>
	[DataMember]
	public double InclusiveTime
	{
		get
		{
			return _InclusiveTime;
		}
		set
		{
			_InclusiveTime = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.Double" />
	/// .</returns>
	[DataMember]
	public double ExclusiveTime
	{
		get
		{
			return _ExclusiveTime;
		}
		set
		{
			_ExclusiveTime = value;
		}
	}

	/// <returns>Returns 
	/// <see cref="T:System.Collections.Generic.List`1" />
	/// .</returns>
	[DataMember]
	public List<TraceInformation> Traces
	{
		get
		{
			return _Traces;
		}
		internal set
		{
			_Traces = value;
		}
	}

	/// <param name="id"></param>
	/// <param name="correlationId"></param>
	/// <param name="title"></param>
	/// <param name="inclusiveTime"></param>
	/// <param name="exclusiveTime"></param>
	public TraceSummary(Guid id, Guid correlationId, string title, double inclusiveTime, double exclusiveTime)
	{
		_Id = id;
		_CorrelationId = correlationId;
		_Title = title;
		_InclusiveTime = inclusiveTime;
		_ExclusiveTime = exclusiveTime;
		_Traces = new List<TraceInformation>();
	}
}
