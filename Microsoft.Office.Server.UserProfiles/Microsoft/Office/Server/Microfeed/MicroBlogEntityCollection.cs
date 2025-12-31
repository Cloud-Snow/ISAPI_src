using System;
using System.Collections;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.Microfeed;

[ClientCallableType(ServerTypeId = "16BAC8FD-FCAE-4318-9463-B0E29C630A48", CollectionChildItemType = typeof(MicroBlogEntity), ValueObject = true)]
[Obsolete("Please use SPSocialActor[] instead", false)]
public class MicroBlogEntityCollection : IEnumerable<MicroBlogEntity>, IEnumerable
{
	private int maxPermissibleEntities;

	private List<MicroBlogEntity> mbEntities;

	[ClientCallableProperty]
	public MicroBlogEntity this[int index] => mbEntities[index];

	internal bool Full => mbEntities.Count == maxPermissibleEntities;

	public MicroBlogEntityCollection(int maxEntities = 3)
	{
		maxPermissibleEntities = maxEntities;
		mbEntities = new List<MicroBlogEntity>();
	}

	public void Add(MicroBlogEntity entity)
	{
		if (mbEntities.Count < maxPermissibleEntities)
		{
			try
			{
				mbEntities.Add(entity);
			}
			catch (Exception)
			{
				throw new MicrofeedException(SPMicrofeedStatusCode.ServerError);
			}
		}
	}

	[ClientCallableMethod]
	public MicroBlogEntity At(int index)
	{
		if (index >= 0 && index < mbEntities.Count)
		{
			return mbEntities[index];
		}
		throw new MicrofeedException(SPMicrofeedStatusCode.InvalidItemId);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public IEnumerator<MicroBlogEntity> GetEnumerator()
	{
		if (mbEntities == null)
		{
			throw new InvalidOperationException();
		}
		return mbEntities.GetEnumerator();
	}

	IEnumerator IEnumerable.GetEnumerator()
	{
		if (mbEntities == null)
		{
			throw new InvalidOperationException();
		}
		return ((IEnumerable)mbEntities).GetEnumerator();
	}

	internal bool Contains(MicroBlogEntity mbEntity)
	{
		return mbEntities.Contains(mbEntity);
	}

	internal void Clear()
	{
		mbEntities.Clear();
	}
}
