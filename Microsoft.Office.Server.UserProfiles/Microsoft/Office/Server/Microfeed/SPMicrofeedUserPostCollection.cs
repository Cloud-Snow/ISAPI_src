using System;
using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Client.Microfeed;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(Name = "MicrofeedUserPostCollection", ServerTypeId = "50D012C7-FCAF-4AB0-ACF3-C622ACFD31FB", CollectionChildItemType = typeof(SPMicrofeedUserPosts), ValueObject = true)]
[Obsolete("This class is for internal use only", false)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SPMicrofeedUserPostCollection : IEnumerable<SPMicrofeedUserPosts>, IEnumerable
{
	private List<SPMicrofeedUserPosts> m_UserPosts;

	public int Count => m_UserPosts.Count;

	public SPMicrofeedUserPosts this[int index] => m_UserPosts[index];

	public SPMicrofeedUserPostCollection()
	{
		m_UserPosts = new List<SPMicrofeedUserPosts>();
	}

	public void Add(SPMicrofeedUserPosts userPost)
	{
		m_UserPosts.Add(userPost);
	}

	public SPMicrofeedUserPosts At(int index)
	{
		if (index >= 0 && index < Count)
		{
			return m_UserPosts[index];
		}
		throw new MicrofeedException(SPMicrofeedStatusCode.InvalidItemId);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public IEnumerator<SPMicrofeedUserPosts> GetEnumerator()
	{
		return m_UserPosts.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		return ((IEnumerable)m_UserPosts).GetEnumerator();
	}

	internal static MicrofeedUserPostCollection ToClient(SPMicrofeedUserPostCollection srvrObj)
	{
		MicrofeedUserPostCollection microfeedUserPostCollection = new MicrofeedUserPostCollection();
		if (srvrObj != null)
		{
			foreach (SPMicrofeedUserPosts userPost in srvrObj.m_UserPosts)
			{
				microfeedUserPostCollection.Add(SPMicrofeedUserPosts.ToClient(userPost));
			}
		}
		return microfeedUserPostCollection;
	}
}
