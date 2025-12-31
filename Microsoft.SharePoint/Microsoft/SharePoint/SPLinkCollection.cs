using System;
using System.Collections;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.SPLink" /> objects.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPLinkCollection : SPBaseCollection
{
	private SPLinkCollectionPair m_lcp;

	private SPLink[] m_al;

	internal override bool IsDirty => m_al == null;

	/// <summary>Gets the link object at the specified index in the collection.</summary>
	/// <param name="index">A 32-bit integer that specifies the index.</param>
	public SPLink this[int index]
	{
		get
		{
			if (IsDirty)
			{
				Undirty();
			}
			return m_al[index];
		}
	}

	/// <summary>Gets the number of link objects in the collection.</summary>
	/// <returns>A 32-bit integer that indicates the number of links.</returns>
	public override int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			if (IsDirty)
			{
				Undirty();
			}
			return m_al.Length;
		}
	}

	internal SPLinkCollection(SPLinkCollectionPair lcp)
	{
		m_lcp = lcp;
	}

	internal void SetLinkInfo(SPWeb web, object[,] data, int cRows)
	{
		SPLink[] array = new SPLink[cRows];
		for (int i = 0; i < cRows; i++)
		{
			char cStatus = (char)(int)data[0, i];
			string sUrl = data[1, i] as string;
			string sUrlParameter = data[2, i] as string;
			Guid gWebId = ((data[3, i] == null) ? Guid.Empty : ((Guid)data[3, i]));
			Guid gFieldId = ((data[4, i] == null) ? Guid.Empty : ((Guid)data[4, i]));
			array[i] = new SPLink(web, cStatus, sUrl, sUrlParameter, gWebId, gFieldId);
		}
		m_al = array;
	}

	internal void Dirty()
	{
		m_al = null;
	}

	internal override object ItemAtIndex(int iIndex)
	{
		return this[iIndex];
	}

	internal override void Undirty()
	{
		m_lcp.EnsureLinkInfo();
	}

	/// <summary>Copies the collection to an array of <see cref="T:Microsoft.SharePoint.SPLink" /> objects starting at the specified index in the array.</summary>
	/// <param name="array">An array of <see cref="T:Microsoft.SharePoint.SPLink" /> objects to which to copy the link collection.</param>
	/// <param name="index">A 32-bit integer specifying the zero-based index in the array at which to begin copying the links.</param>
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.ArrayOfSPTypesParameter)]
	public void CopyTo(SPLink[] array, int index)
	{
		((ICollection)this).CopyTo((Array)array, index);
	}
}
