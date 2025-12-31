using System;
using System.Collections;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.SPTimeZone" /> objects.</summary>
[ClientCallableType(Name = "TimeZoneCollection", ServerTypeId = "117cbf47-7e74-4165-b26b-c24180ab2095", CollectionChildItemType = typeof(SPTimeZone), CollectionIndexerMethodClientName = "GetById", SampleUrl = "{apiroot}/web/RegionalSettings/TimeZones")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPTimeZoneCollection : SPBaseCollection
{
	private ArrayList m_rgTimeZones;

	/// <summary>Gets the number of time zones represented in the collection. </summary>
	/// <returns>A 32-bit integer that indicates the number of time zones.</returns>
	public override int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return m_rgTimeZones.Count;
		}
	}

	/// <summary>Gets the time zone object at the specified index in the collection. In Microsoft Visual C#, this property is the indexer for the <see cref="T:Microsoft.SharePoint.SPTimeZoneCollection" /> class.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPTimeZone" /> object that represents the time zone.</returns>
	/// <param name="index">A 32-bit integer that specifies the index.</param>
	public SPTimeZone this[int index] => (SPTimeZone)m_rgTimeZones[index];

	internal override bool IsDirty => false;

	internal SPTimeZoneCollection(object[,] rgTz)
	{
		m_rgTimeZones = new ArrayList();
		int length = rgTz.GetLength(1);
		for (int i = 0; i < length; i++)
		{
			ushort wID = Convert.ToUInt16(rgTz[0, i], CultureInfo.InvariantCulture);
			string strDisplay = Convert.ToString(rgTz[1, i], CultureInfo.InvariantCulture);
			m_rgTimeZones.Add(new SPTimeZone(wID, strDisplay));
		}
	}

	[ClientCallableMethod(CacheReturnValue = true)]
	internal SPTimeZone GetById(int id)
	{
		for (int i = 0; i < Count; i++)
		{
			SPTimeZone sPTimeZone = this[i];
			if (sPTimeZone.Id == id)
			{
				return sPTimeZone;
			}
		}
		throw new ArgumentOutOfRangeException("id");
	}

	internal TimeZoneInfo GetTimeZoneInfoById(int id)
	{
		for (int i = 0; i < Count; i++)
		{
			SPTimeZone sPTimeZone = this[i];
			if (sPTimeZone.Id == id)
			{
				return TimeZoneInfo.FindSystemTimeZoneById(sPTimeZone.KeyName);
			}
		}
		throw new ArgumentOutOfRangeException("id");
	}

	internal override object ItemAtIndex(int iIndex)
	{
		return this[iIndex];
	}

	internal override void Undirty()
	{
	}
}
