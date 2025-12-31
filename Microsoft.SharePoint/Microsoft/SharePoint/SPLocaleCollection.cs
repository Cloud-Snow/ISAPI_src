using System;
using System.Collections;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.SPLocale" /> objects.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPLocaleCollection : SPBaseCollection
{
	private ArrayList m_rgLocales;

	/// <summary>Gets the number of locales in the collection. </summary>
	/// <returns>A 32-bit integer that indicates the number of locales.</returns>
	public override int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			return m_rgLocales.Count;
		}
	}

	/// <summary>Gets the locale object at the specified index in the collection. In Microsoft Visual C#, this property is the indexer for the <see cref="T:Microsoft.SharePoint.SPLocaleCollection" /> class.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPLocale" /> object that represents the locale. </returns>
	/// <param name="index">A 32-bit integer that specifies the index.</param>
	public SPLocale this[int index]
	{
		get
		{
			if (index < m_rgLocales.Count)
			{
				return (SPLocale)m_rgLocales[index];
			}
			throw new ArgumentException();
		}
	}

	internal override bool IsDirty => false;

	internal SPLocaleCollection(object[,] rgObj)
	{
		m_rgLocales = new ArrayList();
		int length = rgObj.GetLength(1);
		for (int i = 0; i < length; i++)
		{
			int lcid = Convert.ToInt32(rgObj[0, i], CultureInfo.InvariantCulture);
			string name = Convert.ToString(rgObj[1, i], CultureInfo.InvariantCulture);
			m_rgLocales.Add(new SPLocale(lcid, name));
		}
	}

	internal SPLocaleCollection(SPLocale[] rgObj)
	{
		m_rgLocales = new ArrayList();
		int num = rgObj.Length;
		for (int i = 0; i < num; i++)
		{
			int lCID = rgObj[i].LCID;
			string displayName = rgObj[i].DisplayName;
			m_rgLocales.Add(new SPLocale(lCID, displayName));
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
