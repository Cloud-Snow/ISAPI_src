using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Xml.Serialization;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Deployment;

/// <summary>Provides methods and properties to maintain a collection of export objects (SPExportObject instances) for exporting to the content migration package. The collection specifies the scope of the export operation.</summary>
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[XmlType("ExportObjects")]
public sealed class SPExportObjectCollection : SPBaseCollection
{
	private List<SPExportObject> m_deployObjectList;

	private bool m_isDirty;

	/// <summary>Gets the number of export objects that are in the collection.</summary>
	/// <returns>Returns an integer specifying the number of export objects in the collection.</returns>
	public override int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return m_deployObjectList.Count;
		}
	}

	internal override bool IsDirty => m_isDirty;

	/// <summary>Gets an export object in the collection at the specified index.</summary>
	/// <returns>Returns an integer specifying the index at which an export object is located in the collection.</returns>
	/// <param name="index">Integer representing the index at which a given export object resides in the collection.</param>
	public SPExportObject this[int index] => m_deployObjectList[index];

	/// <summary>Instantiates a new instance of the SPExportObjectCollection class. This is the default constructor.</summary>
	public SPExportObjectCollection()
	{
		m_deployObjectList = new List<SPExportObject>();
	}

	/// <summary>Instantiates a new instance of the SPExportObjectCollection class that specifies the initial capacity of the collection.</summary>
	/// <param name="capacity">Integer specifying the number of export objects that the collection is initially capable of storing.</param>
	public SPExportObjectCollection(int capacity)
	{
		m_deployObjectList = new List<SPExportObject>(capacity);
	}

	internal override object ItemAtIndex(int index)
	{
		return m_deployObjectList[index];
	}

	/// <summary>Adds an export object to the collection.</summary>
	/// <param name="exportObj">The export object (<see cref="T:Microsoft.SharePoint.Deployment.SPExportObject" /> instance) that is added to the collection.</param>
	public void Add(SPExportObject exportObj)
	{
		if (exportObj == null)
		{
			throw new ArgumentNullException("exportObj");
		}
		exportObj.Validate();
		m_deployObjectList.Add(exportObj);
		m_isDirty = true;
	}

	/// <summary>Copies an export object into the export object array.</summary>
	/// <param name="exportObjArray">Array of export objects in the collection.</param>
	/// <param name="index">Integer representing the index at which a given export object is placed in the array.</param>
	public void CopyTo(SPExportObject[] exportObjArray, int index)
	{
		if (exportObjArray == null)
		{
			throw new ArgumentNullException("exportObjArray");
		}
		for (int i = 0; i < Count; i++)
		{
			exportObjArray.SetValue(this[i], index + i);
		}
	}

	/// <summary>Clears the list of deployment objects that are contained in the specified object collection.</summary>
	public void Clear()
	{
		m_deployObjectList.Clear();
	}

	internal override void Undirty()
	{
		m_isDirty = false;
	}
}
