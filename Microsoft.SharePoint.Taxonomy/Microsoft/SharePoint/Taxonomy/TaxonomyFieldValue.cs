using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Taxonomy.Internal;

namespace Microsoft.SharePoint.Taxonomy;

/// <summary>Provides property values that are available to a TaxonomyField object.</summary>
[ClientCallableType(ServerTypeId = "19E70ED0-4177-456b-8156-015E4D163FF8", ValueObject = true)]
[DataContract]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class TaxonomyFieldValue
{
	private string label;

	private string guid;

	private int wssId;

	private TaxonomyField field;

	/// <returns>Returns <see cref="T:System.Int32" />.</returns>
	[ClientCallable]
	public int WssId
	{
		get
		{
			return wssId;
		}
		set
		{
			wssId = value;
		}
	}

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	[ClientCallable]
	[DataMember]
	public string Label
	{
		get
		{
			return label;
		}
		set
		{
			label = value;
		}
	}

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	[ClientCallable]
	[DataMember(Name = "TermID")]
	public string TermGuid
	{
		get
		{
			if (string.IsNullOrEmpty(guid))
			{
				if (field == null)
				{
					throw new MemberAccessException("creatingField");
				}
				if (wssId != -1)
				{
					if (TaxonomyField.GetGuidOfWssId(field.ParentList.ParentWeb.Site, field.SspId, wssId, out guid))
					{
						return guid;
					}
					return string.Empty;
				}
				return guid;
			}
			return guid;
		}
		set
		{
			guid = value;
		}
	}

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public string ValidatedString
	{
		get
		{
			if (field == null)
			{
				throw new MemberAccessException("creatingField");
			}
			return field.GetValidatedString(this);
		}
	}

	[ClientCallable]
	internal TaxonomyFieldValue()
	{
	}

	/// <param name="creatingField"></param>
	public TaxonomyFieldValue(SPField creatingField)
		: this(creatingField, throwException: true)
	{
	}

	internal TaxonomyFieldValue(SPField creatingField, bool throwException)
	{
		wssId = -1;
		label = string.Empty;
		guid = string.Empty;
		field = creatingField as TaxonomyField;
		if (throwException && field == null)
		{
			throw new ArgumentNullException("creatingField");
		}
	}

	/// <param name="value"></param>
	public TaxonomyFieldValue(string value)
	{
		InitializeWithValue(value);
	}

	/// <param name="value"></param>
	/// <param name="creatingField"></param>
	public TaxonomyFieldValue(string value, SPField creatingField)
	{
		InitializeTaxonomyField(value, "value", creatingField as TaxonomyField, doRequireField: true);
	}

	private void InitializeTaxonomyField(string fieldValue, string fieldValueParamName, TaxonomyField creatingField, bool doRequireField)
	{
		field = creatingField;
		if (doRequireField && field == null)
		{
			throw new ArgumentNullException("creatingField");
		}
		if (!string.IsNullOrEmpty(fieldValue))
		{
			InitializeWithValue(fieldValue);
			return;
		}
		if (field == null)
		{
			throw new ArgumentNullException(fieldValueParamName);
		}
		label = string.Empty;
		guid = string.Empty;
		wssId = -1;
	}

	internal TaxonomyFieldValue(string fieldValue, TaxonomyField creatingField)
	{
		InitializeTaxonomyField(fieldValue, "fieldValue", creatingField, doRequireField: false);
	}

	/// <returns>Returns <see cref="T:System.String" />.</returns>
	[PermissionSet(SecurityAction.Demand, Name = "FullTrust")]
	public override string ToString()
	{
		StringBuilder stringBuilder = new StringBuilder();
		if (!string.IsNullOrEmpty(label) || !string.IsNullOrEmpty(TermGuid))
		{
			stringBuilder.Append(label);
			stringBuilder.Append(TaxonomyField.TaxonomyGuidLabelDelimiter);
			stringBuilder.Append(TermGuid);
		}
		return stringBuilder.ToString();
	}

	/// <param name="text"></param>
	public void PopulateFromLabelGuidPair(string text)
	{
		if (text != null)
		{
			string[] array = text.Split(TaxonomyField.TaxonomyGuidLabelDelimiter);
			if (array.Length >= 2)
			{
				label = array[0];
				guid = array[checked(array.Length - 1)];
			}
			else
			{
				label = string.Empty;
				guid = text;
			}
			return;
		}
		throw new ArgumentException(Resources.GetString("ErrorValueNotFormatted"));
	}

	private void InitializeWithValue(string value)
	{
		SPFieldLookupValue sPFieldLookupValue = new SPFieldLookupValue(value);
		wssId = sPFieldLookupValue.LookupId;
		if (sPFieldLookupValue.LookupValue != null && sPFieldLookupValue.LookupValue.Contains(TaxonomyField.TaxonomyGuidLabelDelimiter.ToString()))
		{
			string[] array = sPFieldLookupValue.LookupValue.Split(TaxonomyField.TaxonomyGuidLabelDelimiter);
			if (array.Length >= 2)
			{
				label = array[0];
				guid = array[checked(array.Length - 1)];
			}
		}
		else
		{
			label = sPFieldLookupValue.LookupValue;
		}
	}
}
