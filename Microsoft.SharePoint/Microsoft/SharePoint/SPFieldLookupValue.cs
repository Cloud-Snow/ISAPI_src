using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Contains the value for an <see cref="T:Microsoft.SharePoint.SPFieldLookup" /> object.</summary>
[ClientCallableType(Name = "FieldLookupValue", ServerTypeId = "f1d34cc0-9b50-4a78-be78-d5facfcccfb7", ValueObject = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPFieldLookupValue
{
	private const string delimiter = ";#";

	private int m_lookupId;

	private string m_lookupValue;

	private bool m_secretFieldValue;

	/// <summary>Gets or sets the identifier (ID) of the lookup field.</summary>
	/// <returns>A 32-bit integer that specifies the ID of the lookup field.</returns>
	[ClientCallable]
	public int LookupId
	{
		get
		{
			return m_lookupId;
		}
		set
		{
			m_lookupId = value;
			m_lookupValue = null;
		}
	}

	/// <summary>Gets the value of the lookup field as a string.</summary>
	/// <returns>A string that contains the value of the lookup field.</returns>
	[ClientCallableProperty(SetProperty = false)]
	public virtual string LookupValue
	{
		get
		{
			if (IsSecretFieldValue)
			{
				return "***";
			}
			return m_lookupValue;
		}
		protected set
		{
			m_lookupValue = value;
		}
	}

	internal bool IsSecretFieldValue => m_secretFieldValue;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldLookupValue" /> class.</summary>
	public SPFieldLookupValue()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldLookupValue" /> class that is based on the specified field value.</summary>
	/// <param name="fieldValue">A string that contains a field value.</param>
	public SPFieldLookupValue(string fieldValue)
	{
		if (string.IsNullOrEmpty(fieldValue))
		{
			return;
		}
		if (fieldValue == "***")
		{
			m_secretFieldValue = true;
			return;
		}
		int num = fieldValue.IndexOf(";#", StringComparison.Ordinal);
		if (num < 0)
		{
			m_lookupId = ParseLookupId(fieldValue);
			m_lookupValue = string.Empty;
			return;
		}
		m_lookupId = ParseLookupId(fieldValue.Substring(0, num));
		num += 2;
		if (num < fieldValue.Length)
		{
			m_lookupValue = fieldValue.Substring(num, fieldValue.Length - num);
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldLookupValue" /> class that is based on the specified lookup identifier (ID) and value.</summary>
	/// <param name="lookupId">A 32-bit integer that specifies the ID of the lookup field.</param>
	/// <param name="lookupValue">A string that contains the value of the lookup field.</param>
	public SPFieldLookupValue(int lookupId, string lookupValue)
	{
		m_lookupId = lookupId;
		m_lookupValue = lookupValue;
	}

	/// <summary>Returns the name of the Lookup field.</summary>
	/// <returns>A string that contains the name of the field.</returns>
	[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
	public override string ToString()
	{
		if (IsSecretFieldValue)
		{
			return "***";
		}
		if (m_lookupId == 0)
		{
			return null;
		}
		return m_lookupId.ToString(SPCodeReader.FormatProvider) + ";#" + m_lookupValue;
	}

	private int ParseLookupId(string fieldValue)
	{
		if (!int.TryParse(fieldValue, NumberStyles.Integer, CultureInfo.InvariantCulture, out var result))
		{
			throw new ArgumentException();
		}
		return result;
	}
}
