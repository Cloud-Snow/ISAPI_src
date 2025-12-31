using System;
using System.Collections;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.SPLanguage" /> objects.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPLanguageCollection : SPBaseCollection
{
	private ArrayList m_rgCollection;

	/// <summary>Gets the number of languages in the collection. </summary>
	/// <returns>A 32-bit integer that indicates the number of languages.</returns>
	public override int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return m_rgCollection.Count;
		}
	}

	/// <summary>Gets the language object at the specified index in the collection. In Microsoft Visual C#, this property is the indexer for the <see cref="T:Microsoft.SharePoint.SPLanguageCollection" /> class.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPLanguage" /> object that represents the language.</returns>
	/// <param name="index">A 32-bit integer that specifies the index.</param>
	public SPLanguage this[int index]
	{
		get
		{
			if (index >= 0 && index < m_rgCollection.Count)
			{
				return (SPLanguage)m_rgCollection[index];
			}
			throw new ArgumentOutOfRangeException("index", SPResource.GetString("CollectionIndexOutOfRange"));
		}
	}

	internal override bool IsDirty => false;

	internal SPLanguageCollection(object[,] rgObj)
	{
		m_rgCollection = new ArrayList();
		int length = rgObj.GetLength(1);
		for (int i = 0; i < length; i++)
		{
			int lcid = Convert.ToInt32(rgObj[0, i], CultureInfo.InvariantCulture);
			string name = Convert.ToString(rgObj[1, i], CultureInfo.InvariantCulture);
			SPLanguage value = new SPLanguage(lcid, name);
			m_rgCollection.Add(value);
		}
	}

	internal SPLanguageCollection(SPLanguage[] rgObj)
	{
		m_rgCollection = new ArrayList();
		int num = rgObj.Length;
		for (int i = 0; i < num; i++)
		{
			int lCID = rgObj[i].LCID;
			string displayName = rgObj[i].DisplayName;
			string languageTag = rgObj[i].LanguageTag;
			SPLanguage value = new SPLanguage(lCID, displayName, languageTag);
			m_rgCollection.Add(value);
		}
	}

	internal override object ItemAtIndex(int iIndex)
	{
		return this[iIndex];
	}

	internal override void Undirty()
	{
	}
}
