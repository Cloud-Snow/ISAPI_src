using System;
using System.ComponentModel;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Xml.Serialization;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Portal.WebControls;

[HostProtection(SecurityAction.LinkDemand, SharedState = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class ViewConverter : TypeConverter
{
	public override bool CanConvertFrom(ITypeDescriptorContext td, Type t)
	{
		if (t == typeof(string))
		{
			return true;
		}
		return base.CanConvertFrom(td, t);
	}

	public override bool CanConvertTo(ITypeDescriptorContext context, Type destinationType)
	{
		if (destinationType == typeof(string))
		{
			return true;
		}
		return base.CanConvertTo(context, destinationType);
	}

	public override object ConvertFrom(ITypeDescriptorContext td, CultureInfo cultureInfo, object value)
	{
		if (value == null)
		{
			return null;
		}
		if (value is string s)
		{
			new SharePointPermission(PermissionState.Unrestricted).Assert();
			StringReader textReader = new StringReader(s);
			return (View)new XmlSerializer(typeof(View)).Deserialize(textReader);
		}
		return base.ConvertFrom(td, cultureInfo, value);
	}

	public override object ConvertTo(ITypeDescriptorContext context, CultureInfo cultureInfo, object value, Type destinationType)
	{
		if (value == null)
		{
			return null;
		}
		if (destinationType == typeof(string))
		{
			View o = (View)value;
			XmlSerializer xmlSerializer = new XmlSerializer(typeof(View));
			StringWriter stringWriter = new StringWriter(CultureInfo.CurrentCulture);
			xmlSerializer.Serialize(stringWriter, o);
			return stringWriter.ToString();
		}
		return base.ConvertTo(context, cultureInfo, value, destinationType);
	}
}
