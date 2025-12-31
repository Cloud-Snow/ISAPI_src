using System;
using System.Security.Permissions;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.RecordsManagement.RecordsRepository;

/// <summary>Represents a collection of all rules in the repository.</summary>
[Obsolete("The Record Series is deprecated - use the routing rules list.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class RecordSeriesCollection : IDisposable
{
	private SPWeb m_web;

	private SPListItemCollection m_items;

	/// <summary>Gets the total number of <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.RecordSeries" /> objects in this collection.</summary>
	public int Count => m_items.Count;

	/// <summary>Gets the <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.RecordSeries" /> object at the specified <paramref name="index" />.</summary>
	/// <param name="index">Index into the <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.RecordSeriesCollection" /> object.</param>
	public RecordSeries this[int index] => new RecordSeries(m_web, m_items[index][RecordSeries.s_guidRecordSeriesColumnName].ToString(), fDefaultOnFail: false);

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.RecordSeriesCollection" /> class.</summary>
	/// <param name="web">The Web site in which to store this <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.RecordSeriesCollection" /> object.</param>
	public RecordSeriesCollection(SPWeb web)
	{
		m_items = GetRecordSeriesCollection(web);
		m_web = web;
	}

	/// <summary>Releases all unmanaged resources that are used by the <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.RecordSeriesCollection" /> object.</summary>
	public void Dispose()
	{
		if (m_web != null)
		{
			m_web.Close();
			m_web = null;
		}
	}

	/// <summary>true if the given <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.RecordSeries" /> object can be found in the <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.RecordSeriesCollection" /> object; otherwise, returns false.</summary>
	/// <param name="strRecordSeries">The <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.RecordSeries" /> object to find in the <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.RecordSeriesCollection" /> object.</param>
	public bool Contains(string strRecordSeries)
	{
		bool result = false;
		SPListItem recordSeriesListItem = RecordSeries.GetRecordSeriesListItem(m_items, strRecordSeries, fDefaultOnFail: false);
		if (recordSeriesListItem != null)
		{
			result = true;
		}
		return result;
	}

	internal static SPListItemCollection GetRecordSeriesCollection(SPWeb web)
	{
		SPListItemCollection result = null;
		try
		{
			SPList recordSeriesList = GetRecordSeriesList(web);
			if (RecordSeries.FValidRecordSeriesList(recordSeriesList))
			{
				result = recordSeriesList.Items;
			}
		}
		catch
		{
		}
		return result;
	}

	internal static SPList GetRecordSeriesList(SPWeb web)
	{
		return Utility.UniqueListManager.GetList("RecordSeriesID", web, PolicyResourceManager.Ids.RecordSeriesErrorWebDoesHaveRecordSeries);
	}

	/// <summary>Adds a <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.RecordSeries" /> object to the <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.RecordSeriesCollection" /> object.</summary>
	/// <returns>The newly added RecordSeries object.</returns>
	/// <param name="strName">The file type to which the new rule applies.</param>
	/// <param name="strLocation">The storage location in the repository for file types that apply to the new rule.</param>
	/// <param name="strDescription">A human-readable text description that explains the rule.</param>
	/// <param name="rgstrMappings">The list of other file types for which the rule applies.</param>
	/// <param name="strRouter">The custom <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.Router" /> object for the <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.RecordSeries" /> object that is added.</param>
	/// <param name="fDefault">true if this instance is to be configured as the default rule; otherwise, false.</param>
	public RecordSeries Add(string strName, string strLocation, string strDescription, string[] rgstrMappings, string strRouter, bool fDefault)
	{
		throw new InvalidOperationException();
	}

	/// <summary>Adds a custom <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.Router" /> object to the <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.RecordSeriesCollection" /> object.</summary>
	/// <param name="strName">The name of the <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.Router" /> object to add.</param>
	/// <param name="strAssembly">The assembly that stores the <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.Router" /> object.</param>
	/// <param name="strClass">The <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.Router" /> class.</param>
	public void AddRouter(string strName, string strAssembly, string strClass)
	{
		throw new InvalidOperationException();
	}

	/// <summary>Removes the specified <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.Router" /> object from the <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.RecordSeriesCollection" /> object.</summary>
	/// <param name="strName">The <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.Router" /> object to remove.</param>
	public void RemoveRouter(string strName)
	{
		throw new InvalidOperationException();
	}
}
