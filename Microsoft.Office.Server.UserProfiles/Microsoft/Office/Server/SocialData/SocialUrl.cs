using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.SocialData;

/// <summary>Represents a URL that has been tagged at least one time with a <see cref="T:Microsoft.Office.Server.SocialData.SocialTag" />.</summary>
[Obsolete("This class is obsolete")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class SocialUrl
{
	private Uri m_Url;

	private long m_Count;

	private string m_Title;

	private DateTime m_LastModifiedTime;

	/// <summary>Gets a <see cref="T:System.URI" /> object representing the URL of the page that has been tagged.</summary>
	[Obsolete("this property is obsolete")]
	public Uri Url
	{
		get
		{
			return m_Url;
		}
		private set
		{
			m_Url = value;
		}
	}

	[Obsolete("this property is obsolete")]
	public long Count
	{
		get
		{
			return m_Count;
		}
		private set
		{
			m_Count = value;
		}
	}

	/// <summary>A string representing the title of the page at the address of the URL.</summary>
	[Obsolete("this property is obsolete")]
	public string Title
	{
		get
		{
			return m_Title;
		}
		private set
		{
			m_Title = value;
		}
	}

	/// <summary>A <see cref="T:System.DataTime" /> object representing the last time when this URL has been tagged.</summary>
	[Obsolete("this property is obsolete")]
	public DateTime LastModifiedTime
	{
		get
		{
			return m_LastModifiedTime;
		}
		private set
		{
			m_LastModifiedTime = value;
		}
	}

	internal SocialUrl(Uri url, long count)
	{
		if (count < 0)
		{
			throw new ArgumentOutOfRangeException("count");
		}
		Url = url;
		Count = count;
	}

	internal SocialUrl(Uri url, long count, string title, DateTime lastModifiedTime)
		: this(url, count)
	{
		Title = title;
		LastModifiedTime = lastModifiedTime;
	}

	internal static int CompareByCountAscending(SocialUrl u1, SocialUrl u2)
	{
		return u1.Count.CompareTo(u2.Count);
	}

	internal static int CompareByCountDescending(SocialUrl u1, SocialUrl u2)
	{
		return u2.Count.CompareTo(u1.Count);
	}
}
