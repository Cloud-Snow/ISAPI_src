using System;
using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Microfeed;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedPostCollection", ServerTypeId = "{E67F3B82-33DC-4065-B876-E99E6FE672B4}", CollectionChildItemType = typeof(SPMicrofeedPost), ValueObject = true)]
[Obsolete("Please use SPSocialPost[] instead", false)]
public class SPMicrofeedPostCollection : IEnumerable<SPMicrofeedPost>, IEnumerable
{
	private List<SPMicrofeedPost> m_mbReplies;

	public int Count => m_mbReplies.Count;

	public SPMicrofeedPost this[int index] => m_mbReplies[index];

	public SPMicrofeedPostCollection()
	{
		m_mbReplies = new List<SPMicrofeedPost>();
	}

	public static SPMicrofeedPostCollection ToServer(MicrofeedPostCollection clientObj)
	{
		if (clientObj == null)
		{
			return null;
		}
		SPMicrofeedPostCollection sPMicrofeedPostCollection = new SPMicrofeedPostCollection();
		foreach (MicrofeedPost item in clientObj)
		{
			sPMicrofeedPostCollection.Add(SPMicrofeedPost.ToServer(item));
		}
		return sPMicrofeedPostCollection;
	}

	internal void ResolveUserEntities(SPServiceContext callerContext)
	{
		foreach (SPMicrofeedPost mbReply in m_mbReplies)
		{
			mbReply.ResolveUserEntities(callerContext);
		}
	}

	public void Add(SPMicrofeedPost mbpReply)
	{
		m_mbReplies.Add(mbpReply);
	}

	public SPMicrofeedPost At(int index)
	{
		if (index >= 0 && index < Count)
		{
			return m_mbReplies[index];
		}
		throw new MicrofeedException(SPMicrofeedStatusCode.InvalidItemId);
	}

	internal void Sort()
	{
		m_mbReplies.Sort(ComparePosts);
	}

	internal void Clear()
	{
		m_mbReplies.Clear();
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public IEnumerator<SPMicrofeedPost> GetEnumerator()
	{
		return m_mbReplies.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return ((IEnumerable)m_mbReplies).GetEnumerator();
	}

	private static int ComparePosts(SPMicrofeedPost x, SPMicrofeedPost y)
	{
		return y.Modified.CompareTo(x.Modified);
	}
}
