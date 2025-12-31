using System;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Publishing.WebControls;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.WebControls;

namespace Microsoft.SharePoint.Publishing.Fields;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class MediaField : SPFieldMultiLineText
{
	public override BaseFieldControl FieldRenderingControl
	{
		get
		{
			BaseFieldControl baseFieldControl = new MediaFieldControl();
			baseFieldControl.FieldName = base.InternalName;
			return baseFieldControl;
		}
	}

	public override Type FieldValueType => typeof(MediaFieldValue);

	public MediaField(SPFieldCollection fields, string typeName)
		: base(fields, typeName)
	{
	}

	public MediaField(SPFieldCollection fields, string typeName, string displayName)
		: base(fields, typeName, displayName)
	{
		base.RichText = true;
		SetRichTextMode(SPRichTextMode.FullHtml);
	}

	public override object GetFieldValue(string value)
	{
		return MediaFieldValue.FromString(value);
	}

	public override string GetFieldValueAsText(object value)
	{
		if (value is MediaFieldValue value2)
		{
			return GetFieldValueAsHtml(value2);
		}
		return string.Empty;
	}

	public override string GetFieldValueAsHtml(object value)
	{
		if (value is MediaFieldValue mediaFieldValue)
		{
			StringBuilder stringBuilder = new StringBuilder();
			bool flag = !string.IsNullOrEmpty(mediaFieldValue.Title);
			if (flag)
			{
				stringBuilder.Append(base.Title);
			}
			if (!string.IsNullOrEmpty(mediaFieldValue.MediaSource))
			{
				stringBuilder.Append(' ');
				if (flag)
				{
					stringBuilder.Append('(');
				}
				stringBuilder.Append(mediaFieldValue.MediaSource);
				if (flag)
				{
					stringBuilder.Append(')');
				}
			}
			return stringBuilder.ToString();
		}
		return string.Empty;
	}
}
