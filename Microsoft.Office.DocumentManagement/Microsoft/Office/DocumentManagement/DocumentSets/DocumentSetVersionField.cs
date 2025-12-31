using System;

namespace Microsoft.Office.DocumentManagement.DocumentSets;

/// <summary>Represents display information for a <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersion" /> metadata field</summary>
public struct DocumentSetVersionField
{
	private Guid m_Id;

	private object m_Value;

	private string m_Title;

	private string m_FormattedValue;

	private bool m_IsFieldFound;

	private string m_validatedString;

	/// <summary>Gets or sets the unique identifier.</summary>
	/// <returns>The unique identifier.</returns>
	public Guid Id
	{
		get
		{
			return m_Id;
		}
		set
		{
			m_Id = value;
		}
	}

	/// <summary>Gets or sets an object representing the value of the field.</summary>
	/// <returns>An object representing the value of the field.</returns>
	public object Value
	{
		get
		{
			return m_Value;
		}
		set
		{
			m_Value = value;
			ValidatedString = null;
		}
	}

	/// <summary>Gets or sets the title.</summary>
	/// <returns>The title.</returns>
	public string Title
	{
		get
		{
			return m_Title;
		}
		set
		{
			m_Title = value;
		}
	}

	/// <summary>Gets or sets the formatted value of the field.</summary>
	/// <returns>The formatted value of the field.</returns>
	public string FormattedValue
	{
		get
		{
			return m_FormattedValue;
		}
		set
		{
			m_FormattedValue = value;
		}
	}

	/// <summary>Gets or sets a value that indicates that the field is present in the <see cref="T:Microsoft.Office.DocumentManagement.DocumentSets.DocumentSetVersion" /> object.</summary>
	/// <returns>true if the field is present; otherwise, false.</returns>
	public bool IsFieldFound
	{
		get
		{
			return m_IsFieldFound;
		}
		set
		{
			m_IsFieldFound = value;
		}
	}

	internal string ValidatedString
	{
		get
		{
			return m_validatedString;
		}
		set
		{
			m_validatedString = value;
		}
	}
}
