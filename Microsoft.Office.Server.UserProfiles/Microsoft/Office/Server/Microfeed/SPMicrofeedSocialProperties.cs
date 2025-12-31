using System.Runtime.Serialization;

namespace Microsoft.Office.Server.Microfeed;

[DataContract(Name = "SP", Namespace = "")]
internal class SPMicrofeedSocialProperties : IExtensibleDataObject
{
	private ExtensionDataObject extensionDataObject_value;

	private Microsoft.Office.Server.Microfeed.SPFieldParticipantList m_PostSocialIdList;

	public ExtensionDataObject ExtensionData
	{
		get
		{
			return extensionDataObject_value;
		}
		set
		{
			extensionDataObject_value = value;
		}
	}

	[DataMember(Name = "N", EmitDefaultValue = false)]
	private int MaxLikedPosts { get; set; }

	[DataMember(Name = "L", EmitDefaultValue = false)]
	private string LikedPostList { get; set; }

	internal Microsoft.Office.Server.Microfeed.SPFieldParticipantList LikedPosts
	{
		get
		{
			if (m_PostSocialIdList == null)
			{
				m_PostSocialIdList = new Microsoft.Office.Server.Microfeed.SPFieldParticipantList(LikedPostList, distinct: true, nocase: false);
				if (MaxLikedPosts == 0)
				{
					MaxLikedPosts = Microsoft.Office.Server.Microfeed.MicroBlogLimits.MaxLikedPosts;
				}
				m_PostSocialIdList.SetMaxSize(MaxLikedPosts);
			}
			return m_PostSocialIdList;
		}
	}

	internal bool IsLikedPost(string postId)
	{
		return LikedPosts.Contains(postId);
	}

	internal bool SetLike(string postId, Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation operation)
	{
		bool flag = false;
		switch (operation)
		{
		case Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation.Like:
			if (LikedPosts.Count > MaxLikedPosts)
			{
				LikedPosts.RemoveAt(MaxLikedPosts);
			}
			LikedPosts.InsertFront(postId);
			flag = true;
			break;
		case Microsoft.Office.Server.Microfeed.SPMicrofeedLikeOperation.UnLike:
			if (LikedPosts.Contains(postId))
			{
				LikedPosts.Remove(postId);
				flag = true;
			}
			break;
		}
		if (flag)
		{
			LikedPostList = LikedPosts.ToString();
		}
		return flag;
	}
}
