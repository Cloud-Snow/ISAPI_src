using System;
using System.Collections;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Contains the value for an <see cref="T:Microsoft.SharePoint.SPFieldRatingScale" /> object.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPFieldRatingScaleValue
{
	private const string delimiter = ";#";

	private const string numberDelimiter = "#";

	private ArrayList m_alQuestionsWithAnswers = new ArrayList();

	/// <summary>Gets the number of questions that have been answered in the rating scale.</summary>
	/// <returns>A 32-bit integer that indicates the number of questions that have been answered.</returns>
	public int Count => m_alQuestionsWithAnswers.Count;

	/// <summary>Gets the subordinate question and response of a user at the specified index in the collection of subordinate questions of the rating scale.</summary>
	/// <returns>A string that contains the question and response in the following format, which assumes that 2 has been specified as the index and that the user has given 4 as the response: My Third Question;#4</returns>
	/// <param name="index">A 32-bit integer that specifies the index in the collection of subordinate questions.</param>
	public string this[int index]
	{
		get
		{
			if (m_alQuestionsWithAnswers.Count == 0)
			{
				return string.Empty;
			}
			return (string)m_alQuestionsWithAnswers[index];
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldRatingScaleValue" /> class.</summary>
	public SPFieldRatingScaleValue()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldRatingScaleValue" /> class that is based on the specified field value.</summary>
	/// <param name="fieldValue">A string that contains the field value.</param>
	public SPFieldRatingScaleValue(string fieldValue)
	{
		if (string.IsNullOrEmpty(fieldValue))
		{
			return;
		}
		int num = 0;
		while (num < fieldValue.Length)
		{
			int num2 = fieldValue.IndexOf(";#", num);
			if (num2 < 0)
			{
				break;
			}
			string text = fieldValue.Substring(num, num2 - num);
			num = num2 + 2;
			num2 = fieldValue.IndexOf("#", num);
			if (num2 < 0)
			{
				break;
			}
			string text2 = fieldValue.Substring(num, num2 - num);
			m_alQuestionsWithAnswers.Add(text + ";#" + text2);
			num = num2 + 1;
		}
	}

	/// <summary>Adds a value to a specified subordinate question in the survey rating scale.</summary>
	/// <param name="choiceValue">A string that specifies the subordinate question for which a value is being added.</param>
	/// <param name="choiceNumber">A 32-bit integer that specifies the value between <see cref="P:Microsoft.SharePoint.SPFieldRatingScale.GridStartNumber" /> and <see cref="P:Microsoft.SharePoint.SPFieldRatingScale.GridEndNumber" /> that is selected for the subordinate question.</param>
	public void Add(string choiceValue, int choiceNumber)
	{
		m_alQuestionsWithAnswers.Add(choiceValue + ";#" + Convert.ToInt32(choiceNumber, CultureInfo.InvariantCulture));
	}

	/// <summary>Returns a string that contains the questions and answers of a user in a single survey response.</summary>
	/// <returns>A string that contains the questions and responses of a single user in the following format, which assumes that the rating scale has three subordinate questions, and that the user has selected 3 as the rating for all three questions:My First Question;#3#My Second Question;#3#My Third Question;#3#</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		StringBuilder stringBuilder = new StringBuilder(255);
		for (int i = 0; i < m_alQuestionsWithAnswers.Count; i++)
		{
			stringBuilder.Append(m_alQuestionsWithAnswers[i]);
			stringBuilder.Append("#");
		}
		if (stringBuilder.Length <= 0)
		{
			return string.Empty;
		}
		return stringBuilder.ToString();
	}
}
