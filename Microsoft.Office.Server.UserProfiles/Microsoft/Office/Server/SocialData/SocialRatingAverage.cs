using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.SocialData;

/// <summary>Represents the average rating for a specific URL. </summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class SocialRatingAverage
{
	private SocialRatingManager m_Manager;

	private Uri m_Url;

	private float m_Average;

	private long m_Count;

	private DateTime m_LastModifiedTime;

	/// <summary>Gets the <see cref="T:Microsoft.Office.Server.SocialData.SocialRatingManager" /> object that retrieved this SocialRatingAverage.</summary>
	public SocialRatingManager Manager
	{
		get
		{
			return m_Manager;
		}
		private set
		{
			if (value == null)
			{
				throw new ArgumentNullException("Manager");
			}
			m_Manager = value;
		}
	}

	/// <summary>Gets the URL whose average rating is stored by this SocialRatingAverage.</summary>
	public Uri Url
	{
		get
		{
			return m_Url;
		}
		private set
		{
			if (value == null)
			{
				throw new ArgumentNullException("Url");
			}
			m_Url = value;
		}
	}

	/// <summary>Gets the value of the average rating for a specific URL, on a scale of 0-5.</summary>
	public float Average
	{
		get
		{
			return m_Average;
		}
		private set
		{
			m_Average = Convert.ToSingle(Math.Round(value * 10f) / 200.0);
		}
	}

	/// <summary>Gets the number of ratings that a specific URL has received.</summary>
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

	/// <summary>Gets the last time at which the average rating for a URL was updated.</summary>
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

	internal long AverageID { get; private set; }

	internal SocialRatingAverage(SocialRatingManager manager, Uri url, float avg, long count, DateTime lmt, long averageID)
	{
		Manager = manager;
		Url = url;
		Average = avg;
		LastModifiedTime = lmt;
		Count = count;
		AverageID = averageID;
	}
}
