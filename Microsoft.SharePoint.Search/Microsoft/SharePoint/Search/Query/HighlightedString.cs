using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Query;

[DataContract(Namespace = "http://www.microsoft.com/sharepoint/search/KnownTypes/2008/08")]
[Obsolete("This class is obsolete.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class HighlightedString
{
	private string _HighlightedString;

	private int _highlightCount;

	[DataMember]
	public string Value
	{
		get
		{
			return _HighlightedString;
		}
		set
		{
			_HighlightedString = value;
		}
	}

	[DataMember]
	public int HighlightCount
	{
		get
		{
			return _highlightCount;
		}
		set
		{
			_highlightCount = value;
		}
	}

	public HighlightedString()
	{
	}
}
