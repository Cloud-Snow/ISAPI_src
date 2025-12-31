using System;
using System.Collections;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Text;
using System.Web;
using System.Web.UI;
using System.Web.UI.WebControls;
using System.Xml;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint.Publishing.Internal.WebControls;

[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
public abstract class SMDataSourceView : DataSourceView, IStateManager
{
	private SMDataSource associatedDataSource;

	private HttpContext httpContext;

	private bool trackingViewState;

	private StateBag stateBag;

	private uint numberOfTimesCalled;

	private bool cancelPaging;

	private bool cancelSorting;

	public string ViewName
	{
		get
		{
			object obj = ViewState["ViewName"];
			if (obj == null)
			{
				return string.Empty;
			}
			return (string)obj;
		}
		set
		{
			ViewState["ViewName"] = value;
		}
	}

	internal SmtColumnDefinitionCollection ColumnDefinitions => associatedDataSource.ColumnDefinitions;

	public bool CancelPaging
	{
		get
		{
			return cancelPaging;
		}
		set
		{
			cancelPaging = value;
		}
	}

	public bool CancelSorting
	{
		get
		{
			return cancelSorting;
		}
		set
		{
			cancelSorting = value;
		}
	}

	public int MaxRows
	{
		get
		{
			object obj = ViewState["MaxRows"];
			if (obj == null)
			{
				return 0;
			}
			return (int)obj;
		}
		set
		{
			ViewState["MaxRows"] = value;
		}
	}

	public ParameterCollection SelectParameters => OwnerDataSource.SelectParameters;

	public override bool CanDelete => false;

	public override bool CanInsert => false;

	public override bool CanUpdate => false;

	public override bool CanPage => false;

	public override bool CanSort => false;

	public override bool CanRetrieveTotalRowCount => false;

	protected virtual string ViewFilter => string.Empty;

	protected uint NumberOfDataBinds
	{
		get
		{
			return numberOfTimesCalled;
		}
		set
		{
			numberOfTimesCalled = Convert.ToUInt32(value, CultureInfo.InvariantCulture);
		}
	}

	protected SMDataSource OwnerDataSource => associatedDataSource;

	protected HttpContext CurrentContext => httpContext;

	protected StateBag ViewState
	{
		get
		{
			if (stateBag == null)
			{
				stateBag = new StateBag();
				if (trackingViewState)
				{
					((IStateManager)stateBag).TrackViewState();
				}
			}
			return stateBag;
		}
	}

	protected bool IsTrackingViewState => trackingViewState;

	bool IStateManager.IsTrackingViewState => IsTrackingViewState;

	internal SMDataSourceView(SMDataSource owner, string name, HttpContext context)
		: base(owner, name)
	{
		associatedDataSource = owner;
		httpContext = context;
		ViewName = name;
	}

	public virtual IEnumerable Select(DataSourceSelectArguments arguments)
	{
		return ExecuteSelect(arguments);
	}

	protected virtual bool IsDefinedColumn(string candidateColumnName)
	{
		bool result = false;
		if (!string.IsNullOrEmpty(candidateColumnName))
		{
			foreach (string columnName in ColumnDefinitions.ColumnNames)
			{
				string internalName = ColumnDefinitions.GetInternalName(columnName);
				if (internalName.Equals(candidateColumnName))
				{
					result = true;
					break;
				}
			}
		}
		return result;
	}

	private static string EscapeIfRequired(string stringToEsc)
	{
		if (stringToEsc.IndexOfAny(SMFilteredDataSetHelper.arrBadChars) >= 0)
		{
			StringBuilder stringBuilder = new StringBuilder();
			char[] array = stringToEsc.ToCharArray();
			stringBuilder.Append('[');
			for (int i = 0; i < array.Length; i = checked(i + 1))
			{
				if (array[i] == ']')
				{
					stringBuilder.Append("\\");
				}
				stringBuilder.Append(array[i]);
			}
			stringBuilder.Append(']');
			return stringBuilder.ToString();
		}
		return stringToEsc;
	}

	private static string EscapeFilterValIfRequired(string filterVal)
	{
		char c = '\'';
		if (filterVal.IndexOfAny(SMFilteredDataSetHelper.arrBadChars) >= 0)
		{
			StringBuilder stringBuilder = new StringBuilder();
			char[] array = filterVal.ToCharArray();
			foreach (char c2 in array)
			{
				if (c2 == c)
				{
					stringBuilder.Append(c2);
				}
				stringBuilder.Append(c2);
			}
			return stringBuilder.ToString();
		}
		return filterVal;
	}

	protected virtual string GenerateFilterExpression(ParameterCollection parms)
	{
		char value = ' ';
		char value2 = '\'';
		char value3 = '#';
		char value4 = '=';
		string value5 = " AND ";
		StringBuilder stringBuilder = new StringBuilder(string.Empty);
		checked
		{
			for (int i = 0; i < parms.Count; i++)
			{
				Parameter parameter = parms[i];
				string value6 = EscapeIfRequired(parameter.Name);
				string externalName = OwnerDataSource.ColumnDefinitions.GetExternalName(parameter.Name);
				SPFieldType columnType = OwnerDataSource.ColumnDefinitions.GetColumnType(externalName);
				if (parameter.Name.Equals("TypeImage"))
				{
					value6 = "TypeId";
				}
				stringBuilder.Append(value6);
				stringBuilder.Append(value);
				string value7 = EscapeFilterValIfRequired(parameter.DefaultValue);
				switch (columnType)
				{
				case SPFieldType.Text:
					stringBuilder.Append(value4);
					stringBuilder.Append(value2);
					stringBuilder.Append(value7);
					stringBuilder.Append(value2);
					break;
				case SPFieldType.DateTime:
					stringBuilder.Append(value4);
					stringBuilder.Append(value3);
					if (!string.IsNullOrEmpty(parameter.DefaultValue))
					{
						stringBuilder.Append(parameter.DefaultValue);
					}
					else
					{
						stringBuilder.Append(DateTime.MinValue.ToString(CultureInfo.InvariantCulture));
					}
					stringBuilder.Append(value3);
					break;
				case SPFieldType.Integer:
				case SPFieldType.Number:
				case SPFieldType.Currency:
					stringBuilder.Append(value4);
					stringBuilder.Append(parameter.DefaultValue);
					break;
				default:
					stringBuilder.Append(value4);
					stringBuilder.Append(value2);
					stringBuilder.Append(parameter.DefaultValue);
					stringBuilder.Append(value2);
					break;
				}
				if (i < parms.Count - 1)
				{
					stringBuilder.Append(value5);
				}
			}
			return stringBuilder.ToString();
		}
	}

	protected virtual string GenerateCamlFilterExpression(ParameterCollection parms)
	{
		string empty = string.Empty;
		string viewFilter = ViewFilter;
		if (parms.Count == 0 && string.IsNullOrEmpty(viewFilter))
		{
			return empty;
		}
		if (parms.Count == 0)
		{
			return "<Where>" + viewFilter + "</Where>";
		}
		TextWriter textWriter = new StringWriter(CultureInfo.InvariantCulture);
		XmlTextWriter xmlTextWriter = new XmlTextWriter(textWriter);
		xmlTextWriter.WriteStartElement("Where");
		if (!string.IsNullOrEmpty(viewFilter) || parms.Count > 1)
		{
			xmlTextWriter.WriteStartElement("And");
		}
		xmlTextWriter.WriteRaw(viewFilter);
		for (int i = 0; i < parms.Count; i = checked(i + 1))
		{
			Parameter parameter = parms[i];
			string text = parameter.Name;
			string externalName = OwnerDataSource.ColumnDefinitions.GetExternalName(text);
			SPFieldType columnType = OwnerDataSource.ColumnDefinitions.GetColumnType(externalName);
			if (text.Equals("TypeImage"))
			{
				text = "DocIcon";
			}
			if (string.IsNullOrEmpty(text))
			{
				continue;
			}
			string text2 = "Eq";
			if (string.IsNullOrEmpty(parameter.DefaultValue))
			{
				text2 = "IsNull";
			}
			xmlTextWriter.WriteStartElement(text2);
			xmlTextWriter.WriteStartElement("FieldRef");
			xmlTextWriter.WriteStartAttribute("Name");
			xmlTextWriter.WriteName(text);
			xmlTextWriter.WriteEndAttribute();
			xmlTextWriter.WriteEndElement();
			if (text2.Equals("IsNull"))
			{
				xmlTextWriter.WriteEndElement();
				continue;
			}
			switch (columnType)
			{
			case SPFieldType.Text:
				xmlTextWriter.WriteStartElement("Value");
				xmlTextWriter.WriteStartAttribute("Type");
				if (text.Equals("_ModerationStatus"))
				{
					xmlTextWriter.WriteName("ModStat");
				}
				else
				{
					xmlTextWriter.WriteName("Text");
				}
				xmlTextWriter.WriteEndAttribute();
				xmlTextWriter.WriteString(parameter.DefaultValue);
				xmlTextWriter.WriteEndElement();
				break;
			case SPFieldType.DateTime:
			{
				xmlTextWriter.WriteStartElement("Value");
				xmlTextWriter.WriteStartAttribute("Type");
				xmlTextWriter.WriteName("DateTime");
				xmlTextWriter.WriteEndAttribute();
				xmlTextWriter.WriteStartAttribute("IncludeTimeValue");
				xmlTextWriter.WriteString("FALSE");
				xmlTextWriter.WriteEndAttribute();
				xmlTextWriter.WriteStartAttribute("StorageTZ");
				xmlTextWriter.WriteString("FALSE");
				xmlTextWriter.WriteEndAttribute();
				string text4 = string.Empty;
				if (DateTime.TryParse(parameter.DefaultValue, OwnerDataSource.cultureToUse, DateTimeStyles.AssumeLocal, out var result))
				{
					if (!string.IsNullOrEmpty(OwnerDataSource.SiteMgmtContext))
					{
						ObjectSerializer objectSerializer = ObjectSerializer.GetObjectSerializer(OwnerDataSource.SiteMgmtContext);
						result = SPUtility.ParseDate(objectSerializer.Web, parameter.DefaultValue, SPDateFormat.DateOnly, bToUTC: false);
					}
					text4 = SPUtility.CreateISO8601DateTimeFromSystemDateTime(result);
				}
				xmlTextWriter.WriteString(text4);
				xmlTextWriter.WriteEndElement();
				break;
			}
			case SPFieldType.Integer:
				xmlTextWriter.WriteStartElement("Value");
				xmlTextWriter.WriteStartAttribute("Type");
				xmlTextWriter.WriteName("Integer");
				xmlTextWriter.WriteEndAttribute();
				xmlTextWriter.WriteString(parameter.DefaultValue);
				xmlTextWriter.WriteEndElement();
				break;
			case SPFieldType.Number:
				xmlTextWriter.WriteStartElement("Value");
				xmlTextWriter.WriteStartAttribute("Type");
				xmlTextWriter.WriteName("Number");
				xmlTextWriter.WriteEndAttribute();
				xmlTextWriter.WriteString(parameter.DefaultValue);
				xmlTextWriter.WriteEndElement();
				break;
			case SPFieldType.Boolean:
			{
				string text3 = ((string.Compare(parameter.DefaultValue, "Yes", StringComparison.OrdinalIgnoreCase) == 0) ? "1" : "0");
				xmlTextWriter.WriteStartElement("Value");
				xmlTextWriter.WriteStartAttribute("Type");
				xmlTextWriter.WriteName("Boolean");
				xmlTextWriter.WriteEndAttribute();
				xmlTextWriter.WriteString(text3);
				xmlTextWriter.WriteEndElement();
				break;
			}
			case SPFieldType.Lookup:
				xmlTextWriter.WriteStartElement("Value");
				xmlTextWriter.WriteStartAttribute("Type");
				xmlTextWriter.WriteName("Lookup");
				xmlTextWriter.WriteEndAttribute();
				xmlTextWriter.WriteString(parameter.DefaultValue);
				xmlTextWriter.WriteEndElement();
				break;
			default:
				xmlTextWriter.WriteStartElement("Value");
				xmlTextWriter.WriteStartAttribute("Type");
				xmlTextWriter.WriteName("Text");
				xmlTextWriter.WriteEndAttribute();
				xmlTextWriter.WriteString(parameter.DefaultValue);
				xmlTextWriter.WriteEndElement();
				break;
			}
			xmlTextWriter.WriteEndElement();
		}
		if (!string.IsNullOrEmpty(viewFilter) || parms.Count > 1)
		{
			xmlTextWriter.WriteEndElement();
		}
		xmlTextWriter.WriteEndElement();
		xmlTextWriter.Close();
		empty = textWriter.ToString();
		textWriter.Close();
		return empty;
	}

	protected virtual string GenerateCamlSortExpression(string columnName, string direction)
	{
		string empty = string.Empty;
		string text = "<OrderBy>";
		string text2 = "</OrderBy>";
		string text3 = null;
		if (OwnerDataSource.ColumnDefinitions is SmtListColumnDefinitionCollection smtListColumnDefinitionCollection)
		{
			text3 = smtListColumnDefinitionCollection.OrderByClause;
		}
		if (string.IsNullOrEmpty(columnName) && string.IsNullOrEmpty(text3))
		{
			return empty;
		}
		if (string.IsNullOrEmpty(columnName))
		{
			return text + text3 + text2;
		}
		string text4 = (direction.Equals("DESC") ? "FALSE" : "TRUE");
		string text5 = columnName;
		if (text5.Equals("TypeImage"))
		{
			text5 = "DocIcon";
		}
		return text + string.Format(CultureInfo.InvariantCulture, "<FieldRef Name='{0}' Ascending=\"{1}\"/>", new object[2] { text5, text4 }) + text2;
	}

	protected virtual void TrackViewState()
	{
		trackingViewState = true;
		if (stateBag != null)
		{
			((IStateManager)stateBag).TrackViewState();
		}
	}

	protected virtual object SaveViewState()
	{
		object[] array = new object[1] { (stateBag != null) ? ((IStateManager)stateBag).SaveViewState() : null };
		if (array[0] == null)
		{
			return null;
		}
		return array;
	}

	protected virtual void LoadViewState(object savedState)
	{
		if (savedState != null)
		{
			object[] array = (object[])savedState;
			if (array[0] != null)
			{
				((IStateManager)ViewState).LoadViewState(array[0]);
			}
		}
	}

	void IStateManager.LoadViewState(object savedState)
	{
		LoadViewState(savedState);
	}

	object IStateManager.SaveViewState()
	{
		return SaveViewState();
	}

	void IStateManager.TrackViewState()
	{
		TrackViewState();
	}
}
