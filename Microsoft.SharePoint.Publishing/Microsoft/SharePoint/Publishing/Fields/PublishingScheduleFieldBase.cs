using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Deployment;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Publishing.Fields;

/// <summary>Represents the abstract base class for publishing schedule date field classes.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public abstract class PublishingScheduleFieldBase : SPFieldDateTime
{
	internal PublishingScheduleFieldBase(SPFieldCollection fields, string fieldName)
		: base(fields, fieldName)
	{
	}

	internal PublishingScheduleFieldBase(SPFieldCollection fields, string typeName, string displayName)
		: base(fields, typeName, displayName)
	{
	}

	/// <summary>Returns the field value object corresponding to this field and initialized with the string <paramref name="value" /> parameter.</summary>
	/// <param name="value">Initialization parameter for the field value object.</param>
	public override object GetFieldValue(string value)
	{
		if (string.IsNullOrEmpty(value))
		{
			return null;
		}
		DateTime dateTime = DateTime.Parse(value, DateTimeFormatInfo.InvariantInfo, DateTimeStyles.RoundtripKind);
		if (dateTime.Kind == DateTimeKind.Utc || SPImportContext.Current.IsRunning)
		{
			return dateTime;
		}
		object fieldValue = base.GetFieldValue(value);
		if (fieldValue is DateTime value2)
		{
			return DateTime.SpecifyKind(value2, DateTimeKind.Local);
		}
		return fieldValue;
	}

	/// <summary>Returns a serialized, validated string representation of the value object.</summary>
	/// <param name="value">A field value object corresponding to this field.</param>
	public override string GetValidatedString(object value)
	{
		if (value is DateTime dateTime && (dateTime == ScheduledItem.ImmediateDate || dateTime == ScheduledItem.NeverEndDate))
		{
			return null;
		}
		return base.GetValidatedString(value);
	}
}
