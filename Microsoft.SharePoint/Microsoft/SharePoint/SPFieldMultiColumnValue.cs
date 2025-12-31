using System;
using System.Collections.Generic;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Contains the value for an <see cref="T:Microsoft.SharePoint.SPFieldMultiColumn" /> object.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPFieldMultiColumnValue
{
	private const string delimiter = ";#";

	private List<string> m_subColumnValues;

	/// <summary>Gets the delimiter that is used to separate "column" values.</summary>
	/// <returns>A string that contains the delimiter.</returns>
	public static string Delimiter => ";#";

	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.PerSpec)]
	public List<string> ColumnValues => m_subColumnValues;

	/// <summary>Gets the number of "columns" that are represented in the multicolumn field.</summary>
	/// <returns>A 32-bit integer that indicates the number of "columns".</returns>
	public int Count => m_subColumnValues.Count;

	/// <summary>Gets or sets the value of a "column" at the specified index.</summary>
	/// <param name="index">A 32-bit integer that specifies the index in relation to the "columns".</param>
	public string this[int index]
	{
		get
		{
			if (m_subColumnValues.Count == 0)
			{
				return string.Empty;
			}
			return m_subColumnValues[index];
		}
		set
		{
			m_subColumnValues[index] = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldMultiColumnValue" /> class.</summary>
	public SPFieldMultiColumnValue()
	{
		m_subColumnValues = new List<string>();
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldMultiColumnValue" /> class based on the specified number of columns.</summary>
	/// <param name="numberOfSubColumns">A 32-bit integer that specifies the number of columns.</param>
	public SPFieldMultiColumnValue(int numberOfSubColumns)
	{
		m_subColumnValues = new List<string>(numberOfSubColumns);
		for (int i = 0; i < numberOfSubColumns; i++)
		{
			Add(string.Empty);
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldMultiColumnValue" /> class based on the specified field value.</summary>
	/// <param name="fieldValue">A string that specifies the the number of "columns" and the value contained by each. The string consists of delimiter characters (#;) that separate the "column" values, for example, "MyFirstValue#; MySecondValue#;MyThirdValue".</param>
	public SPFieldMultiColumnValue(string fieldValue)
	{
		m_subColumnValues = ParseMultiColumnValue(fieldValue);
	}

	internal static List<string> ParseMultiColumnValue(string fieldValue)
	{
		return ParseMultiColumnValue(fieldValue, SPGlobal.DelimiterType.Internal);
	}

	internal static List<string> ParseMultiColumnValue(string fieldValue, SPGlobal.DelimiterType delimiterType)
	{
		return ParseMultiColumnValue(fieldValue, delimiterType, bIncludeEmpty: false);
	}

	internal static List<string> ParseMultiColumnValue(string fieldValue, SPGlobal.DelimiterType delimiterType, bool bIncludeEmpty)
	{
		List<string> subColumnValues = null;
		if (!TryParseMultiColumnValue(fieldValue, delimiterType, bIncludeEmpty, out subColumnValues))
		{
			throw new ArgumentException();
		}
		return subColumnValues;
	}

	internal static bool TryParseMultiColumnValue(string fieldValue, SPGlobal.DelimiterType delimiterType, bool bIncludeEmpty, out List<string> subColumnValues)
	{
		subColumnValues = new List<string>();
		if (string.IsNullOrEmpty(fieldValue))
		{
			return true;
		}
		string text = ((delimiterType == SPGlobal.DelimiterType.Internal) ? ";#" : ",#");
		if (text.Length != 2)
		{
			return false;
		}
		char c = text[0];
		char c2 = text[1];
		string oldValue = new string(c, 2);
		string newValue = new string(c, 1);
		int num = 0;
		if (fieldValue.StartsWith(text, StringComparison.Ordinal))
		{
			if (bIncludeEmpty)
			{
				subColumnValues.Add(string.Empty);
			}
			num = text.Length;
		}
		int num2 = num;
		bool flag = false;
		while (num2 < fieldValue.Length)
		{
			if (fieldValue[num2] == c)
			{
				num2++;
				if (num2 >= fieldValue.Length)
				{
					break;
				}
				if (fieldValue[num2] == c2)
				{
					if (num2 - 1 > num)
					{
						string text2 = fieldValue.Substring(num, num2 - num - 1);
						if (flag)
						{
							text2 = text2.Replace(oldValue, newValue);
						}
						subColumnValues.Add(text2);
						flag = false;
					}
					else
					{
						subColumnValues.Add(string.Empty);
					}
					num2++;
					num = num2;
				}
				else
				{
					if (fieldValue[num2] != c)
					{
						return false;
					}
					num2++;
					flag = true;
				}
			}
			else
			{
				num2++;
			}
		}
		if (num2 > num)
		{
			string text3 = fieldValue.Substring(num, num2 - num);
			if (flag)
			{
				text3 = text3.Replace(oldValue, newValue);
			}
			subColumnValues.Add(text3);
		}
		else if (bIncludeEmpty)
		{
			subColumnValues.Add(string.Empty);
		}
		return true;
	}

	/// <summary>Adds a "column" to the multicolumn field.</summary>
	/// <param name="subColumnValue">A string that specifies the "column" value to add.</param>
	public void Add(string subColumnValue)
	{
		m_subColumnValues.Add(subColumnValue);
	}

	/// <summary>Returns a string that contains the "column" values separated by their delimiting characters.</summary>
	/// <returns>A string that contains the "column" values.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		return ConvertMultiColumnValueToString(m_subColumnValues, bAddLeadingTailingDelimiter: true);
	}

	internal static string ConvertMultiColumnValueToString(List<string> subColumnValues, bool bAddLeadingTailingDelimiter)
	{
		return ConvertMultiColumnValueToString(subColumnValues, bAddLeadingTailingDelimiter, bPreserveEmpty: false);
	}

	internal static string ConvertMultiColumnValueToString(List<string> subColumnValues, bool bAddLeadingTailingDelimiter, bool bPreserveEmpty)
	{
		bool flag = false;
		StringBuilder stringBuilder = new StringBuilder(255);
		for (int i = 0; i < subColumnValues.Count; i++)
		{
			string text = subColumnValues[i];
			if (!string.IsNullOrEmpty(text))
			{
				text = text.Replace(";", ";;");
			}
			if (!string.IsNullOrEmpty(text))
			{
				flag = true;
			}
			if (bAddLeadingTailingDelimiter || i != 0)
			{
				stringBuilder.Append(";#");
			}
			stringBuilder.Append(text);
		}
		if (flag || bPreserveEmpty)
		{
			if (bAddLeadingTailingDelimiter)
			{
				stringBuilder.Append(";#");
			}
			return stringBuilder.ToString();
		}
		return string.Empty;
	}
}
