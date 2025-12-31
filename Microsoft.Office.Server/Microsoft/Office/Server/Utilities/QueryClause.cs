using System;
using System.Globalization;
using System.Xml;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Utilities;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.Office.Server.Utilities;

internal sealed class QueryClause : IComparable<QueryClause>
{
	internal const string OperatorAnd = "And";

	internal const string OperatorOr = "Or";

	internal const string OperatorEq = "Eq";

	internal const string OperatorIn = "In";

	internal const string OperatorLeq = "Leq";

	internal const string OperatorGeq = "Geq";

	internal const string FieldNameID = "ID";

	internal const string TypeText = "Text";

	internal const string TypeNumber = "Number";

	internal const string TypeInteger = "Integer";

	internal const string TypeCounter = "Counter";

	internal const string TypeLookup = "Lookup";

	internal const string TypeDateTime = "DateTime";

	internal const string DateTimeRenderFormat = "yyyy/MM/dd";

	private const string BasicClauseXmlFormat = "<{0}><FieldRef Name=\"{1}\" /><Value Type=\"{2}\">{3}</Value></{0}>";

	private const string BasicClauseLookupXmlFormat = "<{0}><FieldRef Name=\"{1}\" LookupId=\"TRUE\" /><Value Type=\"{2}\">{3}</Value></{0}>";

	private const string InClauseXmlFormat = "<{0}><FieldRef Name=\"{1}\" /><Values><Value Type=\"{2}\">{3}</Value></Values></{0}>";

	private const string AdditionalInValueSeparatorFormat = "</Value><Value Type=\"{0}\">";

	private const string ToStringFormat = "[{0} ({1}) {2}({3})]";

	private QueryClause secondRangeClause;

	private Guid termId = Guid.Empty;

	private bool termIncludeDescendents;

	private string fieldName = string.Empty;

	private string fieldCamlType = string.Empty;

	private string operatorName = string.Empty;

	private string valueString = string.Empty;

	private string[] valueCollection;

	private string clauseXml = string.Empty;

	private bool lookupFieldClause;

	internal QueryClause SecondRangeClause => secondRangeClause;

	internal Guid TermId
	{
		get
		{
			return termId;
		}
		set
		{
			termId = value;
		}
	}

	internal bool TermIncludeDescendents
	{
		get
		{
			return termIncludeDescendents;
		}
		set
		{
			termIncludeDescendents = value;
		}
	}

	public string FieldName
	{
		get
		{
			return fieldName;
		}
		set
		{
			fieldName = value ?? string.Empty;
		}
	}

	public string FieldCamlType => fieldCamlType;

	public string Operator => operatorName;

	public string ValueString => valueString;

	public string[] ValueCollection => valueCollection;

	internal string ClauseXml => clauseXml;

	public bool IsLookupField => lookupFieldClause;

	public bool IsEquality => "Eq".Equals(Operator, StringComparison.OrdinalIgnoreCase);

	public bool IsDateTimeType => "DateTime".Equals(FieldCamlType, StringComparison.OrdinalIgnoreCase);

	internal bool IsEqualityForIndexing
	{
		get
		{
			bool flag = IsEquality && !IsDateTimeType;
			bool result = ValueCollection != null && 1 == ValueCollection.Length && IsIn;
			if (!flag)
			{
				return result;
			}
			return true;
		}
	}

	public bool IsIn => "In".Equals(Operator, StringComparison.OrdinalIgnoreCase);

	public bool IsRange
	{
		get
		{
			if (!"Geq".Equals(Operator, StringComparison.OrdinalIgnoreCase))
			{
				return "Leq".Equals(Operator, StringComparison.OrdinalIgnoreCase);
			}
			return true;
		}
	}

	public QueryClause(string clauseFieldName, string clauseFieldCamlType, string clauseOperator, string clauseValue)
		: this(clauseFieldName, clauseFieldCamlType, clauseOperator, clauseValue, clauseIsLookupId: false)
	{
	}

	public QueryClause(string clauseFieldName, string clauseFieldCamlType, string clauseOperator, string clauseValue, bool clauseIsLookupId)
	{
		fieldName = clauseFieldName ?? string.Empty;
		fieldCamlType = clauseFieldCamlType ?? string.Empty;
		operatorName = clauseOperator ?? string.Empty;
		valueString = clauseValue ?? string.Empty;
		string str = valueString;
		if (IsDateTimeType && DateTime.TryParse(clauseValue, CultureInfo.InvariantCulture, DateTimeStyles.None, out var result))
		{
			str = SPUtility.CreateISO8601DateTimeFromSystemDateTime(result);
		}
		string text = SPEncode.HtmlEncode(str);
		lookupFieldClause = clauseIsLookupId;
		string format = "<{0}><FieldRef Name=\"{1}\" /><Value Type=\"{2}\">{3}</Value></{0}>";
		if (IsIn)
		{
			format = "<{0}><FieldRef Name=\"{1}\" /><Values><Value Type=\"{2}\">{3}</Value></Values></{0}>";
			text = GetInnerCamlValuesFragment(text);
		}
		else if (IsLookupField)
		{
			format = "<{0}><FieldRef Name=\"{1}\" LookupId=\"TRUE\" /><Value Type=\"{2}\">{3}</Value></{0}>";
		}
		clauseXml = string.Format(CultureInfo.CurrentCulture, format, SPEncode.HtmlEncode(operatorName), SPEncode.HtmlEncode(fieldName), SPEncode.HtmlEncode(fieldCamlType), text);
	}

	private string GetInnerCamlValuesFragment(string commaSeparatedValues)
	{
		if (string.IsNullOrEmpty(commaSeparatedValues))
		{
			return "-1";
		}
		valueCollection = commaSeparatedValues.Split(",".ToCharArray(), StringSplitOptions.RemoveEmptyEntries);
		if (valueCollection.Length < 2)
		{
			return commaSeparatedValues;
		}
		string separator = string.Format(CultureInfo.CurrentCulture, "</Value><Value Type=\"{0}\">", new object[1] { fieldCamlType });
		return string.Join(separator, valueCollection);
	}

	internal QueryClause(XmlNode clauseXmlNode)
	{
		clauseXml = clauseXmlNode.OuterXml;
		operatorName = clauseXmlNode.Name;
		XmlNode firstChild = clauseXmlNode.FirstChild;
		if (firstChild == null)
		{
			return;
		}
		if (firstChild.Attributes["Name"] != null)
		{
			fieldName = firstChild.Attributes["Name"].Value;
		}
		if (firstChild.Attributes["LookupField"] != null || firstChild.Attributes["LookupId"] != null)
		{
			lookupFieldClause = true;
		}
		XmlNode nextSibling = firstChild.NextSibling;
		checked
		{
			if (nextSibling != null && string.Compare("Value", nextSibling.Name, StringComparison.OrdinalIgnoreCase) == 0)
			{
				if (nextSibling.Attributes["Type"] != null)
				{
					fieldCamlType = nextSibling.Attributes["Type"].Value;
				}
				if ("DateTime".Equals(fieldCamlType))
				{
					if (DateTime.TryParse(nextSibling.InnerText, CultureInfo.InvariantCulture, DateTimeStyles.None, out var result))
					{
						valueString = result.ToString("yyyy/MM/dd", CultureInfo.InvariantCulture);
					}
					else
					{
						valueString = nextSibling.InnerText;
					}
				}
				else
				{
					valueString = nextSibling.InnerText;
				}
			}
			else
			{
				if (nextSibling == null || string.Compare("Values", nextSibling.Name, StringComparison.OrdinalIgnoreCase) != 0)
				{
					return;
				}
				string[] array = new string[nextSibling.ChildNodes.Count];
				int num = 0;
				foreach (XmlNode childNode in nextSibling.ChildNodes)
				{
					if (string.Compare("Value", childNode.Name, StringComparison.OrdinalIgnoreCase) == 0)
					{
						array[num] = childNode.InnerText;
						num++;
						if (string.IsNullOrEmpty(fieldCamlType) && childNode.Attributes["Type"] != null)
						{
							fieldCamlType = childNode.Attributes["Type"].Value;
						}
					}
				}
				if (num > 0)
				{
					valueCollection = new string[num];
					for (int num2 = num - 1; num2 >= 0; num2--)
					{
						valueCollection[num2] = array[num2];
					}
					valueString = string.Join(",", array, 0, num);
				}
			}
		}
	}

	internal FilterOperation ConvertToFilterOperation(bool useTermId)
	{
		if (string.IsNullOrEmpty(ValueString) || string.IsNullOrEmpty(FieldName))
		{
			return null;
		}
		FilterOperation filterOperation = new FilterOperation();
		filterOperation.FilterValue = ValueString;
		filterOperation.OperationType = Operator;
		filterOperation.IsFieldLookupId = IsLookupField;
		if (useTermId && Guid.Empty != TermId)
		{
			filterOperation.IsFieldLookupId = true;
			filterOperation.FilterValue = TermId.ToString("B", CultureInfo.InvariantCulture);
			if (TermIncludeDescendents)
			{
				filterOperation.OperationType = "In";
			}
			else
			{
				filterOperation.OperationType = "Eq";
			}
		}
		ULS.SendTraceTag(1647851109u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Verbose, "QueryClause.ConvertToFilterOp(useTermId={7}): {0}:{1}->{2}(IsLookup={3}) From clause: {4}(Term:{5} Desc:{6})", FieldName, filterOperation.OperationType, filterOperation.FilterValue, filterOperation.IsFieldLookupId.ToString(), ToString(), TermId.ToString("B", CultureInfo.InvariantCulture), TermIncludeDescendents.ToString(), useTermId.ToString());
		return filterOperation;
	}

	public void AddSecondRangeClause(QueryClause secondClause)
	{
		QueryClauseCollection queryClauseCollection = new QueryClauseCollection();
		queryClauseCollection.Add(this);
		queryClauseCollection.Add(secondClause);
		clauseXml = queryClauseCollection.GenerateAndedQueryXml();
		secondRangeClause = secondClause;
	}

	internal void CorrectClauseXmlValueType(SPFieldType indexTypeToMatch)
	{
		switch (indexTypeToMatch)
		{
		case SPFieldType.Invalid:
		case SPFieldType.Lookup:
		case SPFieldType.User:
			if (IsIn)
			{
				CorrectClauseXmlValueType(SPFieldType.Integer.ToString(), isLookupField: true);
			}
			break;
		case SPFieldType.Integer:
		case SPFieldType.DateTime:
		case SPFieldType.Boolean:
		case SPFieldType.Number:
		case SPFieldType.Currency:
		case SPFieldType.ContentTypeId:
			CorrectClauseXmlValueType(indexTypeToMatch.ToString(), isLookupField: false);
			break;
		}
	}

	private void CorrectClauseXmlValueType(string newCamlType, bool isLookupField)
	{
		string text = clauseXml;
		string text2 = "Text";
		if (!string.IsNullOrEmpty(FieldCamlType))
		{
			text2 = FieldCamlType;
		}
		clauseXml = ClauseXml.Replace("Type=\"" + text2 + "\"", "Type=\"" + newCamlType + "\"");
		fieldCamlType = newCamlType;
		bool flag = lookupFieldClause;
		if (isLookupField && !ClauseXml.Contains("LookupId=\"TRUE\""))
		{
			clauseXml = ClauseXml.Replace("<FieldRef ", "<FieldRef LookupId=\"TRUE\" ");
		}
		lookupFieldClause = isLookupField;
		ULS.SendTraceTag(1647851110u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Verbose, "Correcting Clause Type[{0}->{1}] Lookup[{2}->{3}] ClauseXml[{4}]->[{5}]", text2, fieldCamlType, flag.ToString(), lookupFieldClause.ToString(), text, clauseXml);
	}

	internal QueryClause ConvertInClauseToOrEQClause()
	{
		if (ValueCollection == null)
		{
			return this;
		}
		QueryClauseCollection queryClauseCollection = new QueryClauseCollection();
		string[] array = ValueCollection;
		foreach (string clauseValue in array)
		{
			QueryClause item = new QueryClause(FieldName, FieldCamlType, "Eq", clauseValue, clauseIsLookupId: true);
			queryClauseCollection.Add(item);
		}
		QueryClause queryClause = new QueryClause(FieldName, FieldCamlType, "Or", ValueString, clauseIsLookupId: true);
		string text = queryClauseCollection.GenerateClauseCollectionQueryXml("Or");
		queryClause.clauseXml = text;
		ULS.SendTraceTag(1642706u, ULSCat.msoulscat_DLC_DM, ULSTraceLevel.Verbose, "Converting IN clause to Or-Eq Clause[{0}]->[{1}] Xml[{2}]->[{3}]", ToString(), queryClause.ToString(), clauseXml, queryClause.clauseXml);
		return queryClause;
	}

	public override string ToString()
	{
		return string.Format(CultureInfo.CurrentCulture, "[{0} ({1}) {2}({3})]", FieldName, Operator, FieldCamlType, ValueString);
	}

	public int CompareTo(QueryClause other)
	{
		QueryClauseCollectionComparer queryClauseCollectionComparer = new QueryClauseCollectionComparer();
		return queryClauseCollectionComparer.Compare(this, other);
	}
}
