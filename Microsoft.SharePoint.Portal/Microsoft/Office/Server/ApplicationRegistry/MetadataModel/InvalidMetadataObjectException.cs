using System;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>This exception is thrown if the metadata object you are trying to access or create is invalid.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class InvalidMetadataObjectException : MetadataException
{
	private string invalidFieldName = StringResourceManager.GetString(LocStringId.ApplicationRegistry_MetadataException_Unknown);

	private MetadataObject invalidMetadataObject;

	/// <summary>Represents the field that is invalid.</summary>
	public string InvalidFieldName
	{
		get
		{
			return invalidFieldName;
		}
		set
		{
			invalidFieldName = value;
		}
	}

	/// <summary>Represents the invalid metadata object.</summary>
	public MetadataObject InvalidMetadataObject
	{
		get
		{
			return invalidMetadataObject;
		}
		set
		{
			invalidMetadataObject = value;
		}
	}

	public override string Message
	{
		get
		{
			if (!base.HasExplicitMessage)
			{
				string text = ((InvalidMetadataObject != null) ? InvalidMetadataObject.Id.ToString(CultureInfo.InvariantCulture) : StringResourceManager.GetString(LocStringId.ApplicationRegistry_MetadataException_Unknown));
				string text2 = ((InvalidMetadataObject != null) ? InvalidMetadataObject.Name.ToString(CultureInfo.InvariantCulture) : StringResourceManager.GetString(LocStringId.ApplicationRegistry_MetadataException_Unknown));
				string text3 = ((base.MetadataObjectType != null) ? base.MetadataObjectType.Name : StringResourceManager.GetString(LocStringId.ApplicationRegistry_MetadataException_MetadataObject));
				return string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_InvalidMetadataObjectException_DefaultMessage), text3, text2, text, InvalidFieldName);
			}
			return base.Message;
		}
	}

	public InvalidMetadataObjectException()
	{
		if (GetType().Equals(typeof(InvalidMetadataObjectException)))
		{
			LogEvent();
		}
	}

	/// <param name="invalidMetadataObject"></param>
	/// <param name="invalidFieldName"></param>
	public InvalidMetadataObjectException(MetadataObject invalidMetadataObject, string invalidFieldName)
		: base((Type)null)
	{
		Initialize(invalidMetadataObject, invalidFieldName);
		if (GetType().Equals(typeof(InvalidMetadataObjectException)))
		{
			LogEvent();
		}
	}

	/// <param name="message"></param>
	public InvalidMetadataObjectException(string message)
		: base(message)
	{
		if (GetType().Equals(typeof(InvalidMetadataObjectException)))
		{
			LogEvent();
		}
	}

	/// <param name="message"></param>
	/// <param name="invalidMetadataObject"></param>
	/// <param name="invalidFieldName"></param>
	public InvalidMetadataObjectException(string message, MetadataObject invalidMetadataObject, string invalidFieldName)
		: base(message, (Type)null)
	{
		Initialize(invalidMetadataObject, invalidFieldName);
		if (GetType().Equals(typeof(InvalidMetadataObjectException)))
		{
			LogEvent();
		}
	}

	/// <param name="message"></param>
	/// <param name="inner"></param>
	public InvalidMetadataObjectException(string message, Exception inner)
		: base(message, inner)
	{
		if (GetType().Equals(typeof(InvalidMetadataObjectException)))
		{
			LogEvent();
		}
	}

	/// <param name="message"></param>
	/// <param name="inner"></param>
	/// <param name="invalidMetadataObject"></param>
	/// <param name="invalidFieldName"></param>
	public InvalidMetadataObjectException(string message, Exception inner, MetadataObject invalidMetadataObject, string invalidFieldName)
		: base(message, inner, null)
	{
		Initialize(invalidMetadataObject, invalidFieldName);
		if (GetType().Equals(typeof(InvalidMetadataObjectException)))
		{
			LogEvent();
		}
	}

	/// <param name="info"></param>
	/// <param name="context"></param>
	protected InvalidMetadataObjectException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
		if (info != null)
		{
			invalidFieldName = info.GetString("invalidMetadataInvalidFieldId");
		}
		if (GetType().Equals(typeof(InvalidMetadataObjectException)))
		{
			LogEvent();
		}
	}

	/// <param name="info"></param>
	/// <param name="context"></param>
	[SecurityPermission(SecurityAction.Demand, SerializationFormatter = true)]
	public override void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		base.GetObjectData(info, context);
		info?.AddValue("invalidMetadataInvalidFieldId", invalidFieldName);
	}

	public override string ToString()
	{
		if (!base.HasExplicitMessage)
		{
			string text = ((InvalidMetadataObject != null) ? InvalidMetadataObject.Id.ToString(CultureInfo.InvariantCulture) : "<unknown>");
			string text2 = ((base.MetadataObjectType != null) ? base.MetadataObjectType.Name : "MetadataObject");
			string text3 = "The " + text2 + " with Id '" + text + "' has an invalid value in Field '" + InvalidFieldName + "'.";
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

	/// <param name="invalidMetadataObject"></param>
	/// <param name="invalidFieldName"></param>
	protected void Initialize(MetadataObject invalidMetadataObject, string invalidFieldName)
	{
		if (invalidMetadataObject != null)
		{
			base.MetadataObjectType = invalidMetadataObject.GetType();
			InvalidMetadataObject = invalidMetadataObject;
		}
		if (invalidFieldName != null && invalidFieldName.Length != 0)
		{
			InvalidFieldName = invalidFieldName;
		}
	}
}
