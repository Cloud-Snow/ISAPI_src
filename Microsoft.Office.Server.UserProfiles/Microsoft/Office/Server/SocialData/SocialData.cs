using System;
using System.Security.Permissions;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.SocialData;

/// <summary>Represents an abstract class that contains properties comprising a piece of social data. </summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public abstract class SocialData
{
	private SocialDataManager m_SocialDataManager;

	private UserProfile m_Owner;

	private Uri m_Url;

	private string m_Title;

	private DateTime m_LastModifiedTime;

	private bool m_fDeleted;

	private bool Deleted
	{
		get
		{
			return m_fDeleted;
		}
		set
		{
			m_fDeleted = value;
		}
	}

	/// <summary>Gets a <see cref="T:Microsoft.Office.Server.UserProfiles.UserProfile" /> that represents the owner of the SocialData object.</summary>
	public UserProfile Owner => m_Owner;

	/// <summary>Gets a <see cref="T:System.Uri" /> object stored by the piece of social data.</summary>
	public Uri Url => m_Url;

	/// <summary>Gets the title of this piece of social data.</summary>
	public string Title
	{
		get
		{
			if (!string.IsNullOrEmpty(m_Title))
			{
				return m_Title;
			}
			return Url.ToString();
		}
	}

	/// <summary>Gets the DateTime object representing the time when the piece of social data was last updated.</summary>
	public DateTime LastModifiedTime
	{
		get
		{
			return m_LastModifiedTime;
		}
		protected set
		{
			m_LastModifiedTime = value;
		}
	}

	/// <summary>Gets the SocialDataManager that instantiated this SocialData object.</summary>
	public SocialDataManager Manager => m_SocialDataManager;

	internal SocialData(SocialDataManager manager, UserProfile owner, Uri url, DateTime lastModifiedTime, string title)
	{
		m_SocialDataManager = manager;
		m_Owner = owner;
		m_Url = url;
		m_Title = title;
		m_LastModifiedTime = lastModifiedTime;
		Deleted = false;
	}

	/// <summary>Determines whether a given piece of social data can be updated. </summary>
	protected void EnsureUpdateAllowed()
	{
		if (Deleted)
		{
			throw new InvalidOperationException();
		}
		if (!Owner.IsSelf)
		{
			throw new UnauthorizedAccessException();
		}
	}

	/// <summary>Abstract method that deletes a piece of social data. </summary>
	protected abstract void DeleteData();

	/// <summary>Deletes the piece of social data after ensuring that it exists and that the current user can change it.</summary>
	public void Delete()
	{
		EnsureUpdateAllowed();
		DeleteData();
		Deleted = true;
	}
}
