using System;
using System.Collections;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.Linq.Provider;

internal class SPServerDataField : SPDataField
{
	private SPField field;

	private SPFieldLookup lookupField;

	private SPFieldMultiChoice choiceField;

	public override string InternalName => field.InternalName;

	public override string Title => field.Title;

	public override string Description => field.Description;

	public override SPDataFieldType FieldType
	{
		get
		{
			if (field is SPFieldCalculated sPFieldCalculated)
			{
				return GetDataFieldType(sPFieldCalculated.OutputType);
			}
			return GetDataFieldType(field.Type);
		}
	}

	public override Guid Id => field.Id;

	public override bool Hidden => field.Hidden;

	public override bool ReadOnlyField
	{
		get
		{
			if (field.ReadOnlyField)
			{
				return !string.Equals(field.InternalName, "ContentTypeId", StringComparison.OrdinalIgnoreCase);
			}
			return false;
		}
	}

	public override bool Required => field.Required;

	public override bool IsCalculated => field is SPFieldCalculated;

	public override IEnumerable Choices => GetFieldAsMultiChoice("Choices").Choices;

	public override bool FillInChoice => GetFieldAsMultiChoice("FillInChoice").FillInChoice;

	public override bool AllowMultipleValues => GetFieldAsLookup("AllowMultipleValues").AllowMultipleValues;

	public override string LookupList => GetFieldAsLookup("LookupList").LookupList;

	public override string LookupDisplayColumn => GetFieldAsLookup("LookupDisplayColumn").LookupField;

	public override string PrimaryFieldId => GetFieldAsLookup("PrimaryFieldId").PrimaryFieldId;

	public SPServerDataField(SPField field)
	{
		this.field = field;
	}

	private static SPDataFieldType GetDataFieldType(SPFieldType fieldType)
	{
		return fieldType switch
		{
			SPFieldType.Integer => SPDataFieldType.Integer, 
			SPFieldType.Text => SPDataFieldType.Text, 
			SPFieldType.Note => SPDataFieldType.Note, 
			SPFieldType.DateTime => SPDataFieldType.DateTime, 
			SPFieldType.Counter => SPDataFieldType.Counter, 
			SPFieldType.Choice => SPDataFieldType.Choice, 
			SPFieldType.Lookup => SPDataFieldType.Lookup, 
			SPFieldType.Boolean => SPDataFieldType.Boolean, 
			SPFieldType.Number => SPDataFieldType.Number, 
			SPFieldType.Currency => SPDataFieldType.Currency, 
			SPFieldType.URL => SPDataFieldType.Url, 
			SPFieldType.Computed => SPDataFieldType.Computed, 
			SPFieldType.Threading => SPDataFieldType.Threading, 
			SPFieldType.Guid => SPDataFieldType.Guid, 
			SPFieldType.MultiChoice => SPDataFieldType.MultiChoice, 
			SPFieldType.GridChoice => SPDataFieldType.GridChoice, 
			SPFieldType.Calculated => SPDataFieldType.Calculated, 
			SPFieldType.File => SPDataFieldType.File, 
			SPFieldType.Attachments => SPDataFieldType.Attachments, 
			SPFieldType.User => SPDataFieldType.User, 
			SPFieldType.Recurrence => SPDataFieldType.Recurrence, 
			SPFieldType.CrossProjectLink => SPDataFieldType.CrossProjectLink, 
			SPFieldType.ModStat => SPDataFieldType.ModStat, 
			SPFieldType.Error => SPDataFieldType.Error, 
			SPFieldType.ContentTypeId => SPDataFieldType.ContentTypeId, 
			SPFieldType.PageSeparator => SPDataFieldType.PageSeparator, 
			SPFieldType.ThreadIndex => SPDataFieldType.ThreadIndex, 
			SPFieldType.WorkflowStatus => SPDataFieldType.WorkflowStatus, 
			SPFieldType.AllDayEvent => SPDataFieldType.AllDayEvent, 
			SPFieldType.WorkflowEventType => SPDataFieldType.WorkflowEventType, 
			SPFieldType.Geolocation => SPDataFieldType.Geolocation, 
			SPFieldType.MaxItems => SPDataFieldType.MaxItems, 
			_ => SPDataFieldType.Invalid, 
		};
	}

	private SPFieldLookup GetFieldAsLookup(string propertyName)
	{
		if (lookupField == null)
		{
			lookupField = field as SPFieldLookup;
			if (lookupField == null)
			{
				ULS.SendTraceTag(6877203u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "Property '{0}' is not a lookup property", propertyName);
				throw new InvalidOperationException(Resources.GetString("NonApplicableProperty", propertyName));
			}
		}
		return lookupField;
	}

	private SPFieldMultiChoice GetFieldAsMultiChoice(string propertyName)
	{
		if (choiceField == null)
		{
			choiceField = field as SPFieldMultiChoice;
			if (choiceField == null)
			{
				ULS.SendTraceTag(6877204u, ULSCat.msoulscat_WSS_RESTfulListData, ULSTraceLevel.Medium, "Property '{0}' is not multichoice", propertyName);
				throw new InvalidOperationException(Resources.GetString("NonApplicableProperty", propertyName));
			}
		}
		return choiceField;
	}
}
