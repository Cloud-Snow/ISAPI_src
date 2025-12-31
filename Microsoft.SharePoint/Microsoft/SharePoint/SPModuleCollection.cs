using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.SPModule" /> objects.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPModuleCollection : SPBaseCollection
{
	private SPWeb m_web;

	private SPModule[] m_rgmodule;

	/// <summary>Gets the parent site of the collection.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the parent site.</returns>
	public SPWeb Web => m_web;

	/// <summary>Gets the number of modules in the collection. </summary>
	/// <returns>A 32-bit integer that specifies the number of modules.</returns>
	public override int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return m_rgmodule.Length;
		}
	}

	/// <summary>Gets the module object at the specified index in the collection. In Microsoft Visual C#, this property is the indexer for the <see cref="T:Microsoft.SharePoint.SPModuleCollection" /> class.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPModule" /> object that represents the module.</returns>
	/// <param name="index">A 32-bit integer that specifies the index.</param>
	public SPModule this[int index]
	{
		get
		{
			if (index < 0 || index >= Count)
			{
				throw new ArgumentOutOfRangeException();
			}
			return m_rgmodule[index];
		}
	}

	internal override bool IsDirty => false;

	internal SPModuleCollection(SPWeb web, SPModule[] rgmodule)
	{
		m_web = web;
		m_rgmodule = rgmodule;
	}

	internal override object ItemAtIndex(int iIndex)
	{
		return this[iIndex];
	}

	internal override void Undirty()
	{
	}
}
