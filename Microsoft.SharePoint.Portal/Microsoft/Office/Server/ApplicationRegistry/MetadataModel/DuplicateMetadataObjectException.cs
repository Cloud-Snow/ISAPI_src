using System;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>This is just like the InvalidMetadataObjectException class, except that it includes a reference to the duplicate object as well as which field is causing the collision. These fields are not guaranteed to be populated; it is a best effort. When they are populated, they will contain the correct information.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class DuplicateMetadataObjectException : InvalidMetadataObjectException
{
	public override string Message
	{
		get
		{
			if (!base.HasExplicitMessage)
			{
				string text = ((base.InvalidMetadataObject != null) ? base.InvalidMetadataObject.Id.ToString(CultureInfo.InvariantCulture) : StringResourceManager.GetString(LocStringId.ApplicationRegistry_MetadataException_Unknown));
				string text2 = ((base.InvalidMetadataObject != null) ? base.InvalidMetadataObject.Name.ToString(CultureInfo.InvariantCulture) : StringResourceManager.GetString(LocStringId.ApplicationRegistry_MetadataException_Unknown));
				string text3 = ((base.MetadataObjectType != null) ? base.MetadataObjectType.Name : StringResourceManager.GetString(LocStringId.ApplicationRegistry_MetadataException_MetadataObject));
				return string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_DuplicateMetadataObjectException_DefaultMessage), text3, text2, text, base.InvalidFieldName);
			}
			return base.Message;
		}
	}

	public DuplicateMetadataObjectException()
	{
		if (GetType().Equals(typeof(DuplicateMetadataObjectException)))
		{
			LogEvent();
		}
	}

	/// <param name="duplicateMetadataObject"></param>
	/// <param name="duplicateFieldName"></param>
	public DuplicateMetadataObjectException(MetadataObject duplicateMetadataObject, string duplicateFieldName)
		: base(duplicateMetadataObject, duplicateFieldName)
	{
		if (GetType().Equals(typeof(DuplicateMetadataObjectException)))
		{
			LogEvent();
		}
	}

	/// <param name="message"></param>
	public DuplicateMetadataObjectException(string message)
		: base(message)
	{
		if (GetType().Equals(typeof(DuplicateMetadataObjectException)))
		{
			LogEvent();
		}
	}

	/// <param name="message"></param>
	/// <param name="duplicateMetadataObject"></param>
	/// <param name="duplicateFieldName"></param>
	public DuplicateMetadataObjectException(string message, MetadataObject duplicateMetadataObject, string duplicateFieldName)
		: base(message, duplicateMetadataObject, duplicateFieldName)
	{
		if (GetType().Equals(typeof(DuplicateMetadataObjectException)))
		{
			LogEvent();
		}
	}

	/// <param name="message"></param>
	/// <param name="inner"></param>
	public DuplicateMetadataObjectException(string message, Exception inner)
		: base(message, inner)
	{
		if (GetType().Equals(typeof(DuplicateMetadataObjectException)))
		{
			LogEvent();
		}
	}

	/// <param name="message"></param>
	/// <param name="inner"></param>
	/// <param name="duplicateMetadataObject"></param>
	/// <param name="duplicateFieldName"></param>
	public DuplicateMetadataObjectException(string message, Exception inner, MetadataObject duplicateMetadataObject, string duplicateFieldName)
		: base(message, inner, duplicateMetadataObject, duplicateFieldName)
	{
		if (GetType().Equals(typeof(DuplicateMetadataObjectException)))
		{
			LogEvent();
		}
	}

	/// <param name="info"></param>
	/// <param name="context"></param>
	protected DuplicateMetadataObjectException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
		if (GetType().Equals(typeof(DuplicateMetadataObjectException)))
		{
			LogEvent();
		}
	}

	public override string ToString()
	{
		if (!base.HasExplicitMessage)
		{
			string text = ((base.InvalidMetadataObject != null) ? base.InvalidMetadataObject.Id.ToString(CultureInfo.InvariantCulture) : "<unknown>");
			string text2 = ((base.MetadataObjectType != null) ? base.MetadataObjectType.Name : "MetadataObject");
			string text3 = "The " + text2 + " with Id '" + text + "' has a value in Field '" + base.InvalidFieldName + "' that is duplicated.";
			text3 = text3 + "\nStack Trace: " + StackTrace + "\n";
			if (base.InnerException != null)
			{
				text3 += "\n------------------------\n";
				text3 += "Inner Exception: \n";
				text3 = text3 + base.InnerException.ToString() + "\n";
			}
			return text3;
		}
		return base.ToString();
	}
}
