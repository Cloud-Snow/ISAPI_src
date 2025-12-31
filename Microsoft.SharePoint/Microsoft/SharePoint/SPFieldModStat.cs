using System;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.MobileControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a field that contains content approval status.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public class SPFieldModStat : SPFieldChoice
{
	private string statusApproved;

	private string statusRejected;

	private string statusPending;

	private string statusDraft;

	private string statusScheduled;

	/// <summary>Gets the value type of the field when the field type has its own value type.</summary>
	/// <returns>A System.Type object that represents the value type.</returns>
	public override Type FieldValueType => typeof(int);

	internal override bool ShowInVersionHistoryDefault => !base.Hidden;

	/// <summary>Gets the mobile field type control that is used to render the field.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.MobileControls.SPMobileBaseFieldControl" /> object that represents the control.</returns>
	[Obsolete("The System.Web.Mobile.dll assembly has been deprecated and should no longer be used. For information about how to develop ASP.NET mobile applications, see http://go.microsoft.com/fwlink/?LinkId=157231.")]
	[SubsetCallableExcludeMember(SubsetCallableExcludeMemberType.UnsupportedSPType)]
	public override SPMobileBaseFieldControl FieldRenderingMobileControl => new SPMobileModStatField();

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.SPFieldModStat" /> class.</summary>
	/// <param name="fields"></param>
	/// <param name="fieldName">A string that contains the name of the new field.</param>
	public SPFieldModStat(SPFieldCollection fields, string fieldName)
		: base(fields, fieldName)
	{
	}

	internal SPFieldModStat(SPFieldCollection fields, int index)
		: base(fields, index)
	{
	}

	/// <summary>Converts the specified value into a field type value object when the field type requires a complex data type that is different from the parent field type.</summary>
	/// <returns>An object that represents the field type value object.</returns>
	/// <param name="value">A string to convert into a field type value object.</param>
	public override object GetFieldValue(string value)
	{
		if (string.IsNullOrEmpty(value))
		{
			return value;
		}
		return Convert.ToInt32(value, CultureInfo.InvariantCulture);
	}

	/// <summary>Returns the field value as plain text.</summary>
	/// <returns>A string that contains the value as plain text, for example, without HTML.</returns>
	/// <param name="value">An object that represents the value to convert.</param>
	public override string GetFieldValueAsText(object value)
	{
		if (value == null)
		{
			return string.Empty;
		}
		if (statusApproved == null)
		{
			statusApproved = SPResource.GetString(CultureInfo.CurrentUICulture, "ModerationStatusApproved");
			statusRejected = SPResource.GetString(CultureInfo.CurrentUICulture, "ModerationStatusRejected");
			statusPending = SPResource.GetString(CultureInfo.CurrentUICulture, "ModerationStatusPending");
			statusDraft = SPResource.GetString(CultureInfo.CurrentUICulture, "ModerationStatusDraft");
			statusScheduled = SPResource.GetString(CultureInfo.CurrentUICulture, "ModerationStatusScheduled");
		}
		string text = ((!(value is string)) ? Convert.ToString(value, CultureInfo.InvariantCulture) : ((string)value));
		if (text == null || text.Length != 1)
		{
			throw new ArgumentOutOfRangeException();
		}
		return text[0] switch
		{
			'0' => statusApproved, 
			'1' => statusRejected, 
			'2' => statusPending, 
			'3' => statusDraft, 
			'4' => statusScheduled, 
			_ => throw new ArgumentOutOfRangeException(), 
		};
	}

	/// <summary>Returns the content approval status based on the specified value.</summary>
	/// <returns>A string that contains an <see cref="T:Microsoft.SharePoint.SPModerationStatusType" /> value that indicates the content approval status.</returns>
	/// <param name="value">An object that represents the value to convert.</param>
	public static string TextFieldValueFromValue(object value)
	{
		if (value == null)
		{
			return string.Empty;
		}
		return Convert.ToInt32(value, CultureInfo.InvariantCulture) switch
		{
			0 => SPResource.GetString(CultureInfo.InvariantCulture, "ModerationStatusApproved"), 
			1 => SPResource.GetString(CultureInfo.InvariantCulture, "ModerationStatusRejected"), 
			2 => SPResource.GetString(CultureInfo.InvariantCulture, "ModerationStatusPending"), 
			3 => SPResource.GetString(CultureInfo.InvariantCulture, "ModerationStatusDraft"), 
			4 => SPResource.GetString(CultureInfo.InvariantCulture, "ModerationStatusScheduled"), 
			_ => throw new ArgumentOutOfRangeException(), 
		};
	}
}
