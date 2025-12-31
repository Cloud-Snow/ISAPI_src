using System;
using System.Collections;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Contains the value for an <see cref="T:Microsoft.SharePoint.SPFieldLookup" /> object.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPFieldMultiChoiceValue
{
	private const string delimiter = ";#";

	private ArrayList m_choiceValues = new ArrayList();

	/// <summary>Gets the delimiter that is used to separate multichoice values.</summary>
	/// <returns>A string that contains the delimiter. The default delimiter is a semicolon followed by a pound sign (;#).</returns>
	public static string Delimiter => ";#";

	/// <summary>Gets the number of values in the field.</summary>
	/// <returns>A 32-bit integer that indicates the number of values.</returns>
	public int Count => m_choiceValues.Count;

	/// <summary>Gets the value at the specified index in the collection of values.</summary>
	/// <returns>A string that contains the value at the specified index.</returns>
	/// <param name="index">A 32-bit integer that specifies the index.</param>
	public string this[int index]
	{
		get
		{
			if (m_choiceValues.Count == 0)
			{
				return string.Empty;
			}
			return (string)m_choiceValues[index];
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldMultiChoiceValue" /> class.</summary>
	public SPFieldMultiChoiceValue()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldMultiChoiceValue" /> class based on the specified value.</summary>
	/// <param name="fieldValue">A string that contains the field value.</param>
	public SPFieldMultiChoiceValue(string fieldValue)
	{
		if (string.IsNullOrEmpty(fieldValue))
		{
			return;
		}
		if (!fieldValue.StartsWith(Delimiter))
		{
			fieldValue = ";#" + fieldValue + ";#";
		}
		int num = 2;
		while (num < fieldValue.Length)
		{
			int num2 = fieldValue.IndexOf(";#", num);
			if (num2 < 0)
			{
				break;
			}
			if (num2 > num)
			{
				string value = fieldValue.Substring(num, num2 - num);
				m_choiceValues.Add(value);
			}
			num = num2 + 2;
		}
	}

	/// <summary>Adds a value to the collection of multichoice values.</summary>
	/// <param name="choiceValue">A string that contains the value to add to the collection of multichoice values.</param>
	public void Add(string choiceValue)
	{
		m_choiceValues.Add(choiceValue);
	}

	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		StringBuilder stringBuilder = new StringBuilder(255);
		for (int i = 0; i < m_choiceValues.Count; i++)
		{
			if (!string.IsNullOrEmpty((string)m_choiceValues[i]))
			{
				stringBuilder.Append(";#");
				stringBuilder.Append(m_choiceValues[i]);
			}
		}
		if (stringBuilder.Length > 0)
		{
			stringBuilder.Append(";#");
			return stringBuilder.ToString();
		}
		return string.Empty;
	}
}
