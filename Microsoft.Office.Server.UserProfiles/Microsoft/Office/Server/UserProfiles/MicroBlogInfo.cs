using System;
using System.Collections.Generic;

namespace Microsoft.Office.Server.UserProfiles;

internal sealed class MicroBlogInfo
{
	private int m_unreadMentions;

	private string m_lastPostId;

	private string m_socialProperties;

	private List<FollowedItem> m_followedItems;

	private Guid m_listId;

	internal Guid ListId
	{
		get
		{
			return m_listId;
		}
		set
		{
			m_listId = value;
		}
	}

	internal int UnreadMentions
	{
		get
		{
			return m_unreadMentions;
		}
		set
		{
			m_unreadMentions = value;
		}
	}

	internal string LastPostId
	{
		get
		{
			return m_lastPostId;
		}
		set
		{
			m_lastPostId = value;
		}
	}

	internal string SocialProperties
	{
		get
		{
			return m_socialProperties;
		}
		set
		{
			m_socialProperties = value;
		}
	}

	internal FollowedItem[] FollowedItems => m_followedItems.ToArray();

	internal void AddItem(FollowedItem item)
	{
		m_followedItems.Add(item);
	}

	internal MicroBlogInfo()
	{
		m_unreadMentions = 0;
		m_followedItems = new List<FollowedItem>();
	}
}
