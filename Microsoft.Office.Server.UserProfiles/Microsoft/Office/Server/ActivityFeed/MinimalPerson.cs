using System;
using System.Data.SqlClient;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.Office.Server.Utilities;
using Microsoft.Office.Server.WebControls.UserProfileHelper;

namespace Microsoft.Office.Server.ActivityFeed;

/// <summary>Contains the minimum amount of information required to create a SyndicationPerson object.</summary>
public class MinimalPerson
{
	internal enum Index
	{
		RecordId,
		Email,
		PreferredName,
		AccountName,
		PictureUrl,
		ColleagueRecordId,
		ItemSecurity,
		ColleagueRights
	}

	private Guid m_PartitionId;

	private long m_RecordId;

	private string m_Email;

	private string m_PreferredName;

	private string m_AccountName;

	private string m_PictureUrl;

	private long m_ColleagueRecordId;

	private int m_ItemSecurity;

	private int m_ColleagueRights;

	/// <summary>Gets a value that identifies the data partition for this MinimalPerson object.</summary>
	public Guid PartitionId
	{
		get
		{
			return m_PartitionId;
		}
		internal set
		{
			m_PartitionId = value;
		}
	}

	/// <summary>Gets a record identifier for this MinimalPerson object.</summary>
	public long RecordId
	{
		get
		{
			return m_RecordId;
		}
		internal set
		{
			m_RecordId = value;
		}
	}

	/// <summary>Gets a string representing the e-mail address of this MinimalPerson object.</summary>
	public string Email
	{
		get
		{
			return m_Email;
		}
		internal set
		{
			m_Email = value;
		}
	}

	/// <summary>Gets a string value representing the preferred name of this MinimalPerson.</summary>
	/// <returns>Returns 
	/// <see cref="T:System.String" />
	/// .</returns>
	public string PreferredName
	{
		get
		{
			return m_PreferredName;
		}
		internal set
		{
			m_PreferredName = value;
		}
	}

	/// <summary>Gets a string value representing the account name of this MinimalPerson object.</summary>
	public string AccountName
	{
		get
		{
			return m_AccountName;
		}
		internal set
		{
			m_AccountName = value;
		}
	}

	internal string PictureUrl
	{
		get
		{
			return m_PictureUrl;
		}
		set
		{
			m_PictureUrl = value;
		}
	}

	/// <summary>Gets or sets a URL pointing to a picture for this MinimalPerson object.</summary>
	public Uri PictureUri => new Uri(PictureUrl);

	/// <summary>Gets an identifier for the list of people who will choose to consume the published events of this MinimalPerson object.</summary>
	public long ColleagueRecordId
	{
		get
		{
			return m_ColleagueRecordId;
		}
		internal set
		{
			m_ColleagueRecordId = value;
		}
	}

	/// <summary>Gets a value indicating the security level of the published events of this MinimalPerson object.</summary>
	public int ItemSecurity
	{
		get
		{
			return m_ItemSecurity;
		}
		internal set
		{
			m_ItemSecurity = value;
		}
	}

	internal int ColleagueRights
	{
		get
		{
			return m_ColleagueRights;
		}
		set
		{
			m_ColleagueRights = value;
		}
	}

	internal MinimalPerson(Guid partitionId, long recordId, string email, string preferredName, string accountName, string pictureUrl)
	{
		PartitionId = partitionId;
		RecordId = recordId;
		Email = email;
		PreferredName = preferredName;
		AccountName = accountName;
		PictureUrl = pictureUrl;
		ColleagueRecordId = -1L;
		ItemSecurity = -1;
		ColleagueRights = UserProfile.AllViewerRights;
	}

	internal MinimalPerson(Guid partitionId, long recordId, string email, string preferredName, string accountName, string pictureUrl, long colleagueRecordId, int itemSecurity, int colleagueRights)
	{
		PartitionId = partitionId;
		RecordId = recordId;
		Email = email;
		PreferredName = preferredName;
		AccountName = accountName;
		PictureUrl = pictureUrl;
		ColleagueRecordId = colleagueRecordId;
		ItemSecurity = itemSecurity;
		ColleagueRights = colleagueRights;
	}

	/// <summary>Creates a MinimalPerson object from the specified UserProfile object.</summary>
	/// <param name="user">The UserProfile object to be converted into a MinimalPerson.</param>
	public MinimalPerson(UserProfile user)
	{
		if (user == null)
		{
			throw new ArgumentNullException("user");
		}
		PartitionId = user.PartitionID;
		RecordId = user.RecordId;
		Email = user["WorkEmail"].Value as string;
		PreferredName = user["PreferredName"].Value as string;
		AccountName = user["AccountName"].Value as string;
		PictureUrl = user["PictureURL"].Value as string;
		ColleagueRecordId = -1L;
		ItemSecurity = -1;
		ColleagueRights = UserProfile.AllViewerRights;
	}

	internal MinimalPerson(Guid partitionId, long recordId)
		: this(partitionId, recordId, null, null, null, null)
	{
	}

	internal MinimalPerson(Guid partitionId, SqlDataReader sqlReader, bool colleagueInfoPresent)
	{
		PartitionId = partitionId;
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlReader, 0, ref m_RecordId);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlReader, 1, ref m_Email);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlReader, 2, ref m_PreferredName);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlReader, 3, ref m_AccountName);
		Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlReader, 4, ref m_PictureUrl);
		if (colleagueInfoPresent)
		{
			Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlReader, 5, ref m_ColleagueRecordId);
			Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlReader, 6, ref m_ItemSecurity);
			Microsoft.Office.Server.ActivityFeed.ActivityFeedSchemaMapping.ParseValue(sqlReader, 7, ref m_ColleagueRights);
		}
	}

	/// <summary>Converts this MinimalPerson into an Entity.</summary>
	/// <param name="objManager">The ActivityManager object associated with this application.</param>
	public Entity CreateEntity(ActivityManager objManager)
	{
		if (objManager == null)
		{
			throw new ArgumentNullException("objManager");
		}
		Entity entity = new Entity();
		entity.Id = RecordId;
		entity.AccountName = AccountName;
		if (string.IsNullOrEmpty(Email))
		{
			entity.Email = AccountName;
		}
		else
		{
			entity.Email = Email;
		}
		if (string.IsNullOrEmpty(PreferredName))
		{
			entity.Name = AccountName;
		}
		else
		{
			entity.Name = PreferredName;
		}
		if (!string.IsNullOrEmpty(PictureUrl))
		{
			entity.Picture = PictureUrl;
		}
		if (objManager != null && objManager.m_UPAProxy != null)
		{
			string strUrl = Microsoft.Office.Server.WebControls.UserProfileHelper.PersonalSpaceGlobal.EnsureTrailingSlash(objManager.UserProfileManager.MySiteHostUrl) + "person.aspx";
			strUrl = UrlUtility.SafeAppendQueryStringParameter(strUrl, "accountname", AccountName);
			entity.Href = strUrl;
		}
		entity.Type = "user";
		return entity;
	}
}
