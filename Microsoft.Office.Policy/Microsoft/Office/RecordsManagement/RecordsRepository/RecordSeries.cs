using System;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.RecordsManagement.RecordsRepository;

/// <summary>Represents a rule.</summary>
[Obsolete("The Record Series is deprecated - use the routing rules list.")]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class RecordSeries : IDisposable
{
	internal const string s_strWebPropRecordSeriesListGuid = "RecordSeriesID";

	internal const string strRecordSeriesColumnInternalNameDisplayName = "LinkTitle";

	internal const string strRecordSeriesColumnInternalNameName = "Title";

	internal const string strRecordSeriesColumnInternalNameLocationDisplay = "_dlc_RecordSeries_Location";

	internal const string strRecordSeriesColumnInternalNameLocationGuid = "_dlc_RecordSeries_LocationGuid";

	internal const string strRecordSeriesColumnInternalNameDescription = "_dlc_RecordSeries_Description";

	internal const string strRecordSeriesColumnInternalNameDefault = "_dlc_RecordSeries_Default";

	internal const string strRecordSeriesColumnInternalNameMappings = "_dlc_RecordSeries_Aliases";

	internal static Guid s_guidRecordSeriesColumnLocationDisplay = new Guid("{2C104CD4-686D-412a-8199-D819E665DA0E}");

	internal static Guid s_guidRecordSeriesColumnLocationGuid = new Guid("{71A186F3-BCED-40d7-B709-B458B497E6BF}");

	internal static Guid s_guidRecordSeriesColumnDescription = new Guid("{6CDE2A7F-BAB1-4b59-BE1E-F1200B27DB74}");

	internal static Guid s_guidRecordSeriesColumnMappings = new Guid("{CD615899-0CB3-411d-B1C9-4E3293FCEF80}");

	internal static Guid s_guidRecordSeriesColumnDefault = new Guid("{E24078D4-4B8B-4ace-9544-C78C9A4E2037}");

	internal static Guid s_guidRecordSeriesColumnNameForView = new Guid("{82642ec8-ef9b-478f-acf9-31f7d45fbc31}");

	internal static Guid s_guidRecordSeriesColumnName = new Guid("{fa564e0f-0c70-4ab9-b863-0177e6ddd247}");

	internal static char chMappingDelimiter = '/';

	private SPWeb m_web;

	private SPListItem m_itemRecordSeries;

	private Guid m_guidLocationOverride;

	private string m_strRequestedRecordSeries;

	/// <summary>Gets the file type to which the rule applies.</summary>
	/// <returns>A string containing the file type.</returns>
	public string Name => StrGetField(s_guidRecordSeriesColumnName);

	/// <summary>Gets the storage location in the repository for file types that apply to the rule.</summary>
	/// <returns>The SPList object that applies to the rule.</returns>
	public SPList Location
	{
		get
		{
			string text = StrGetField(s_guidRecordSeriesColumnLocationGuid);
			if (!string.IsNullOrEmpty(text))
			{
				return m_web.Lists[new Guid(text)];
			}
			return m_web.Lists[StrGetField(s_guidRecordSeriesColumnLocationDisplay)];
		}
	}

	internal Guid LocationOverride
	{
		get
		{
			return m_guidLocationOverride;
		}
		set
		{
			m_guidLocationOverride = value;
		}
	}

	/// <summary>Gets the human-readable text that explains the rule.</summary>
	/// <returns>A string that contains the description for the rule.</returns>
	public string Description => StrGetField(s_guidRecordSeriesColumnDescription);

	/// <summary>Gets a Boolean value that specifies whether the rule is configured as the default rule.</summary>
	/// <returns>A Boolean value that specifies whether the rule is configured as the default rule.</returns>
	public bool Default => (bool)m_itemRecordSeries[s_guidRecordSeriesColumnDefault];

	/// <summary>Gets the list of other file types for which the rule applies. </summary>
	public string[] Mappings => GetMappings(m_itemRecordSeries);

	/// <summary>Gets the custom <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.Router" /> for this rule.</summary>
	public Router Router
	{
		get
		{
			string text = null;
			try
			{
				text = StrGetField(Router.s_guidRecordSeriesColumnRouter);
			}
			catch (ArgumentException)
			{
				text = null;
			}
			if (string.IsNullOrEmpty(text) || text == "None")
			{
				return null;
			}
			return Router.GetRouterFromList(text, m_itemRecordSeries.ParentList);
		}
	}

	/// <summary>Gets the requested record routing for this rule.</summary>
	public string RequestedRecordRouting => m_strRequestedRecordSeries;

	/// <summary>Gets the content type for this rule.</summary>
	public SPContentType ContentType
	{
		get
		{
			SPList location = Location;
			return location.ContentTypes[0];
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.RecordSeries" /> class.</summary>
	/// <param name="web">The Web site in which to store this <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.RecordSeries" /> object.</param>
	/// <param name="recordSeries">The <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.RecordSeries" /> instance to initialize.</param>
	/// <param name="fDefaultOnFail">true if the default <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.RecordSeries" /> instance should be used if this instance fails to initialize; otherwise false.</param>
	public RecordSeries(SPWeb web, string recordSeries, bool fDefaultOnFail)
	{
		m_itemRecordSeries = GetRecordSeriesListItem(web, recordSeries, fDefaultOnFail);
		if (m_itemRecordSeries == null)
		{
			throw new ArgumentException("recordSeries");
		}
		m_guidLocationOverride = Guid.Empty;
		m_web = web;
		if (!string.IsNullOrEmpty(recordSeries))
		{
			m_strRequestedRecordSeries = recordSeries;
		}
	}

	internal RecordSeries(SPListItem item)
	{
		if (!FValidRecordSeriesList(item.ParentList))
		{
			throw new ArgumentException();
		}
		m_itemRecordSeries = item;
		m_guidLocationOverride = Guid.Empty;
		m_web = item.ParentList.ParentWeb;
	}

	/// <summary>Releases all unmanaged resources that are used by the <see cref="T:Microsoft.Office.RecordsManagement.RecordsRepository.RecordSeries" /> object.</summary>
	public void Dispose()
	{
	}

	/// <summary>Gets the specified field as a string.</summary>
	/// <param name="guidFieldId">The GUID of the field to get.</param>
	protected string StrGetField(Guid guidFieldId)
	{
		object obj = m_itemRecordSeries[guidFieldId];
		string result = null;
		if (obj != null)
		{
			result = obj.ToString();
		}
		return result;
	}

	/// <summary>Deletes the current rule.</summary>
	public void Delete()
	{
		m_itemRecordSeries.Delete();
	}

	/// <summary>Gets the list URL for the specified <see cref="T:Microsoft.SharePoint.SPWeb" />.</summary>
	/// <param name="web">The specified <see cref="T:Microsoft.SharePoint.SPWeb" />.</param>
	public static string ListUrl(SPWeb web)
	{
		StringBuilder stringBuilder = new StringBuilder();
		if (web != null)
		{
			SPList sPList = null;
			try
			{
				sPList = RecordSeriesCollection.GetRecordSeriesList(web);
			}
			catch
			{
			}
			if (sPList != null)
			{
				stringBuilder.Append(sPList.DefaultViewUrl);
			}
		}
		if (stringBuilder.Length <= 0)
		{
			return null;
		}
		return stringBuilder.ToString();
	}

	internal static SPListItem GetRecordSeriesListItem(SPWeb web, string recordSeries, bool fDefaultOnFail)
	{
		if (web == null)
		{
			throw new ArgumentNullException("web");
		}
		SPListItem result = null;
		try
		{
			SPList recordSeriesList = RecordSeriesCollection.GetRecordSeriesList(web);
			if (FValidRecordSeriesList(recordSeriesList))
			{
				result = GetRecordSeriesListItem(recordSeriesList.Items, recordSeries, fDefaultOnFail);
			}
		}
		catch
		{
		}
		return result;
	}

	internal static SPListItem GetRecordSeriesListItem(SPListItemCollection items, string recordSeries, bool fDefaultOnFail)
	{
		if (items == null)
		{
			throw new ArgumentNullException("items");
		}
		SPListItem sPListItem = null;
		try
		{
			SPListItem sPListItem2 = ((items.Count > 0) ? items[0] : null);
			for (int i = 0; i < items.Count; i++)
			{
				if (string.Equals(items[i][s_guidRecordSeriesColumnName].ToString(), recordSeries, StringComparison.OrdinalIgnoreCase) || RgstrContainsStr(GetMappings(items[i]), recordSeries, fIgnoreCase: true))
				{
					sPListItem = items[i];
					break;
				}
				if ((bool)items[i][s_guidRecordSeriesColumnDefault])
				{
					sPListItem2 = items[i];
				}
			}
			if (sPListItem == null && fDefaultOnFail)
			{
				sPListItem = sPListItem2;
			}
		}
		catch
		{
		}
		return sPListItem;
	}

	internal static bool RgstrContainsStr(string[] rgstr, string strSearch, bool fIgnoreCase)
	{
		bool result = false;
		if (rgstr != null && !string.IsNullOrEmpty(strSearch))
		{
			for (int i = 0; i < rgstr.Length; i++)
			{
				if (string.Equals(rgstr[i], strSearch, fIgnoreCase ? StringComparison.OrdinalIgnoreCase : StringComparison.Ordinal))
				{
					result = true;
					break;
				}
			}
		}
		return result;
	}

	internal static string[] GetMappings(SPListItem listitem)
	{
		string[] array = new string[0];
		try
		{
			if (listitem != null)
			{
				string text = listitem[s_guidRecordSeriesColumnMappings] as string;
				if (!string.IsNullOrEmpty(text))
				{
					string[] array2 = text.Split(chMappingDelimiter);
					int num = 0;
					int i;
					for (i = 0; i < array2.Length; i++)
					{
						if (array2[i].Length > 0)
						{
							num++;
						}
					}
					array = new string[num];
					i = 0;
					int num2 = 0;
					for (; i < array2.Length; i++)
					{
						if (array2[i].Length > 0)
						{
							array[num2] = array2[i];
							num2++;
						}
					}
				}
			}
		}
		catch
		{
		}
		return array;
	}

	internal static bool FValidRecordSeriesList(SPList listRecordSeries)
	{
		bool result = false;
		try
		{
			if (listRecordSeries != null)
			{
				SPFieldCollection fields = listRecordSeries.Fields;
				if (fields != null && fields[s_guidRecordSeriesColumnLocationDisplay] != null && fields[s_guidRecordSeriesColumnLocationGuid] != null && fields[s_guidRecordSeriesColumnDescription] != null && fields[s_guidRecordSeriesColumnMappings] != null && fields[s_guidRecordSeriesColumnDefault] != null)
				{
					result = true;
				}
			}
		}
		catch (ArgumentException)
		{
			result = false;
		}
		return result;
	}
}
