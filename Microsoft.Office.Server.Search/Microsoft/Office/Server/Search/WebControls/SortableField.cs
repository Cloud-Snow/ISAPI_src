using System.Web.UI.WebControls;
using System.Xml.Serialization;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.Office.Server.Search.WebControls;

public class SortableField
{
	private const string ASCENDING_VALUE = "asc";

	private const string DESCENDING_VALUE = "dec";

	public const string FASTSEARCH_SORTING_ASCENDING_PREFIX = "+";

	public const string FASTSEARCH_SORTING_DESCENDING_PREFIX = "-";

	private string fieldId;

	private bool doDisplay;

	private bool isDefault;

	private string fqlFormula;

	private string displayText;

	private bool supportsSortDirection;

	private Microsoft.Office.Server.Search.Query.SortDirection defaultSortDirection;

	private bool isSS14RankProfile;

	private ManagedType managedType = ManagedType.Text;

	[XmlElement("FieldID")]
	public string FieldID
	{
		get
		{
			if (fieldId != null)
			{
				return fieldId.ToLowerInvariant();
			}
			return fieldId;
		}
		set
		{
			fieldId = value;
		}
	}

	[XmlElement("Display")]
	public bool Display
	{
		get
		{
			return doDisplay;
		}
		set
		{
			doDisplay = value;
		}
	}

	[XmlElement("FQLFormula")]
	public string FQLFormula
	{
		get
		{
			return fqlFormula;
		}
		set
		{
			fqlFormula = value;
		}
	}

	[XmlElement("DisplayText")]
	public string DisplayText
	{
		get
		{
			return displayText;
		}
		set
		{
			displayText = value;
		}
	}

	[XmlAttribute(AttributeName = "SupportsSortDirection")]
	public bool SupportsSortDirection
	{
		get
		{
			return supportsSortDirection;
		}
		set
		{
			supportsSortDirection = value;
		}
	}

	[XmlAttribute(AttributeName = "DefaultSortDirection")]
	public Microsoft.Office.Server.Search.Query.SortDirection DefaultSortDirection
	{
		get
		{
			return defaultSortDirection;
		}
		set
		{
			defaultSortDirection = value;
		}
	}

	[XmlAttribute(AttributeName = "IsSS14RankProfile")]
	public bool IsSS14RankProfile
	{
		get
		{
			return isSS14RankProfile;
		}
		set
		{
			isSS14RankProfile = value;
		}
	}

	[XmlAttribute(AttributeName = "IsDefault")]
	public bool IsDefault
	{
		get
		{
			return isDefault;
		}
		set
		{
			isDefault = value;
		}
	}

	[XmlAttribute(AttributeName = "Type")]
	public ManagedType Type
	{
		get
		{
			return managedType;
		}
		set
		{
			managedType = value;
		}
	}

	internal string GetLocalizedDisplayAscDesc(bool ascending)
	{
		if (Type == ManagedType.Datetime)
		{
			if (ascending)
			{
				return string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsSortingNewestFirstLabel), DisplayText);
			}
			return string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsSortingOldestFirstLabel), DisplayText);
		}
		if (ascending)
		{
			return string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsSortingAscendingLabel), DisplayText);
		}
		return string.Format(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsSortingDescendingLabel), DisplayText);
	}

	internal ListItem[] GetLocalizedSortDirectionDropDownItems()
	{
		if (Type == ManagedType.Datetime)
		{
			return GetNewesOldestSortDirectionDropDownItems();
		}
		return GetAscDescSortDirectionDropDownItems();
	}

	private ListItem[] GetAscDescSortDirectionDropDownItems()
	{
		return new ListItem[2]
		{
			new ListItem(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsSortingAscending), "asc"),
			new ListItem(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsSortingDescending), "dec")
		};
	}

	private ListItem[] GetNewesOldestSortDirectionDropDownItems()
	{
		return new ListItem[2]
		{
			new ListItem(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsSortingNewestFirst), "dec"),
			new ListItem(Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsSortingOldestFirst), "asc")
		};
	}

	public override string ToString()
	{
		return string.Concat(" \nfieldId: ", fieldId, " \n\tdisplayText: ", displayText, " \n\tdoDisplay: ", doDisplay, " \n\tfqlformula: ", fqlFormula, " \n\tsupportsSortDirection: ", supportsSortDirection, " \n\tdefaultSortDirection: ", defaultSortDirection, " \n\tisSS14RankProfile: ", isSS14RankProfile, " \n\ttype: ", managedType, " \n\tisDefault: ", isDefault);
	}

	public string GetFSSortProperty(bool ascending)
	{
		if (Type == ManagedType.Datetime)
		{
			return (ascending ? "-" : "+") + FieldID;
		}
		return (ascending ? "+" : "-") + FieldID;
	}

	public bool IsAscendingSort(bool ascendingSort)
	{
		if (Type == ManagedType.Datetime)
		{
			return !ascendingSort;
		}
		return ascendingSort;
	}

	public SortableField()
	{
	}
}
