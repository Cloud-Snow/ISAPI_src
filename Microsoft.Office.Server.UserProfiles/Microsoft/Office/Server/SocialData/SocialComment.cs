using System;
using System.Security.Permissions;
using Microsoft.Office.Server.UserProfiles;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.SocialData;

/// <summary>Contains properties that represent a social comment. </summary>
[Obsolete("This class is deprecated")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public sealed class SocialComment : SocialData
{
	private long m_CommentID;

	private string m_Comment;

	private bool m_IsHighPriority;

	internal long CommentID => m_CommentID;

	/// <summary>Gets the SocialCommentManager object that instantiated this SocialComment object.</summary>
	[Obsolete("this property is deprecated")]
	public new SocialCommentManager Manager => base.Manager as SocialCommentManager;

	/// <summary>Gets a <see cref="T:System.String" /> representing the contents of the social comment.</summary>
	[Obsolete("this property is deprecated")]
	public string Comment
	{
		get
		{
			return m_Comment;
		}
		set
		{
			if (string.IsNullOrEmpty(value))
			{
				throw new ArgumentException(null, "value");
			}
			m_Comment = value;
		}
	}

	/// <summary>Gets a Boolean value indicating whether a social comment has a high priority.</summary>
	[Obsolete("this property is deprecated")]
	public bool IsHighPriority
	{
		get
		{
			return m_IsHighPriority;
		}
		set
		{
			m_IsHighPriority = value;
		}
	}

	internal SocialComment(SocialCommentManager manager, long commentID, UserProfile owner, Uri url, DateTime lastModifiedTime, string comment, bool isHighPriority, string title)
		: base(manager, owner, url, lastModifiedTime, title)
	{
		Microsoft.Office.Server.SocialData.SocialDataGlobal.LogCallStack();
		m_CommentID = commentID;
		m_Comment = comment;
		m_IsHighPriority = isHighPriority;
	}

	/// <summary>Deletes the data in a social comment.</summary>
	protected override void DeleteData()
	{
		Manager.DeleteComment(CommentID);
	}

	/// <summary>Updates the social comment and changes the LastModifiedTime property.</summary>
	[Obsolete("this method is deprecated")]
	public void Update()
	{
		EnsureUpdateAllowed();
		base.LastModifiedTime = Manager.UpdateComment(CommentID, Comment, IsHighPriority);
	}
}
