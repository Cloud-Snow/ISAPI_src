using System;
using System.Collections.Generic;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Deployment;

/// <summary>Maintains a listing of <see cref="T:Microsoft.SharePoint.Deployment.SPImportObject" /> instances in the collection.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPImportObjectCollection : SPBaseCollection
{
	private List<SPImportObject> m_deployObjectList;

	private bool m_isDirty;

	/// <summary>Gets the number of items currently in the collection.</summary>
	/// <returns>Returns an integer that specifies the number of <see cref="T:Microsoft.SharePoint.Deployment.SPImportObject" /> instances in the collection.</returns>
	public override int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return m_deployObjectList.Count;
		}
	}

	internal override bool IsDirty => m_isDirty;

	/// <summary>Gets the <see cref="T:Microsoft.SharePoint.Deployment.SPImportObject" /> instance at the specified indexed location in the collection.</summary>
	/// <param name="index">The indexed location of the <see cref="T:Microsoft.SharePoint.Deployment.SPImportObject" /> instance in the collection.</param>
	public SPImportObject this[int index] => m_deployObjectList[index];

	/// <summary>Creates a new instance of the <see cref="T:Microsoft.SharePoint.Deployment.SPImportObjectCollection" /> class.</summary>
	public SPImportObjectCollection()
	{
		m_deployObjectList = new List<SPImportObject>();
	}

	/// <summary>Creates a new instance of the <see cref="T:Microsoft.SharePoint.Deployment.SPImportObjectCollection" /> class and provides an integer value that specifies the number of items that the collection is able to contain initially.</summary>
	/// <param name="capacity">The number of objects that the collection is able to contain initially.</param>
	public SPImportObjectCollection(int capacity)
	{
		m_deployObjectList = new List<SPImportObject>(capacity);
	}

	internal override object ItemAtIndex(int index)
	{
		return m_deployObjectList[index];
	}

	internal void Add(SPImportObject importObj)
	{
		if (importObj == null)
		{
			throw new ArgumentNullException("importObj");
		}
		m_deployObjectList.Add(importObj);
		m_isDirty = true;
	}

	/// <summary>Copies the elements of an array of <see cref="T:Microsoft.SharePoint.Deployment.SPImportObject" /> objects, starting at the specified array index.</summary>
	/// <param name="importObjArray">The array of <see cref="Microsoft.SharePoint.Deployment.SPImportObject" /> objects to which  the collection is copied.</param>
	/// <param name="index">A 32-bit integer that specifies the array index at which to start copying the collection.</param>
	public void CopyTo(SPImportObject[] importObjArray, int index)
	{
		if (importObjArray == null)
		{
			throw new ArgumentNullException("importObjArray");
		}
		for (int i = 0; i < Count; i++)
		{
			importObjArray.SetValue(this[i], index + i);
		}
	}

	internal override void Undirty()
	{
		m_isDirty = false;
	}

	internal void Validate()
	{
		Dictionary<Guid, string> dictionary = new Dictionary<Guid, string>();
		foreach (SPImportObject deployObject in m_deployObjectList)
		{
			if (deployObject.Type != SPDeploymentObjectType.ListItem)
			{
				continue;
			}
			string value = null;
			if (dictionary.TryGetValue(deployObject.ParentId, out value))
			{
				if (deployObject.TargetParentUrl.CompareTo(value) != 0)
				{
					throw new SPException(SPResource.GetString("InvalidTargetUrl"));
				}
			}
			else
			{
				dictionary.Add(deployObject.ParentId, deployObject.TargetParentUrl);
			}
		}
	}
}
