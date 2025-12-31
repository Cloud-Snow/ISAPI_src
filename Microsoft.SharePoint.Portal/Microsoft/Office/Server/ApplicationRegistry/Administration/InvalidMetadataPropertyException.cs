using System;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Administration;

/// <summary>This exception is thrown if a metadata property is invalid.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class InvalidMetadataPropertyException : MetadataException
{
	private string invalidPropertyName = StringResourceManager.GetString(LocStringId.ApplicationRegistry_MetadataException_Unknown);

	private string metadataObjectName = StringResourceManager.GetString(LocStringId.ApplicationRegistry_MetadataException_Unknown);

	/// <summary>Represents the name of the invalid property.</summary>
	public string InvalidPropertyName
	{
		get
		{
			return invalidPropertyName;
		}
		set
		{
			invalidPropertyName = value;
		}
	}

	/// <summary>Represents the name of the metadata object that contains the invalid property.</summary>
	public string MetadataObjectName
	{
		get
		{
			return metadataObjectName;
		}
		set
		{
			metadataObjectName = value;
		}
	}

	public override string Message
	{
		get
		{
			if (!base.HasExplicitMessage)
			{
				string text = ((base.MetadataObjectType != null) ? base.MetadataObjectType.Name : StringResourceManager.GetString(LocStringId.ApplicationRegistry_MetadataException_MetadataObject));
				return string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_InvalidMetadataPropertyException_DefaultMessage), new object[3] { MetadataObjectName, text, InvalidPropertyName });
			}
			return base.Message;
		}
	}

	public InvalidMetadataPropertyException()
	{
		if (GetType().Equals(typeof(InvalidMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	/// <param name="metadataObjectType"></param>
	public InvalidMetadataPropertyException(Type metadataObjectType)
		: base(metadataObjectType)
	{
		if (GetType().Equals(typeof(InvalidMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	/// <param name="invalidPropertyName"></param>
	/// <param name="metadataObjectName"></param>
	/// <param name="metadataObjectType"></param>
	public InvalidMetadataPropertyException(string invalidPropertyName, string metadataObjectName, Type metadataObjectType)
		: base(metadataObjectType)
	{
		this.invalidPropertyName = ((invalidPropertyName != null) ? invalidPropertyName : "");
		this.metadataObjectName = ((metadataObjectName != null) ? metadataObjectName : "");
		if (GetType().Equals(typeof(InvalidMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	/// <param name="message"></param>
	public InvalidMetadataPropertyException(string message)
		: base(message)
	{
		if (GetType().Equals(typeof(InvalidMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	/// <param name="message"></param>
	/// <param name="invalidPropertyName"></param>
	/// <param name="metadataObjectName"></param>
	/// <param name="metadataObjectType"></param>
	public InvalidMetadataPropertyException(string message, string invalidPropertyName, string metadataObjectName, Type metadataObjectType)
		: base(message, metadataObjectType)
	{
		this.invalidPropertyName = ((invalidPropertyName != null) ? invalidPropertyName : "");
		this.metadataObjectName = ((metadataObjectName != null) ? metadataObjectName : "");
		if (GetType().Equals(typeof(InvalidMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	/// <param name="message"></param>
	/// <param name="inner"></param>
	public InvalidMetadataPropertyException(string message, Exception inner)
		: base(message, inner)
	{
		if (GetType().Equals(typeof(InvalidMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	/// <param name="message"></param>
	/// <param name="inner"></param>
	/// <param name="invalidPropertyName"></param>
	/// <param name="metadataObjectName"></param>
	/// <param name="metadataObjectType"></param>
	public InvalidMetadataPropertyException(string message, Exception inner, string invalidPropertyName, string metadataObjectName, Type metadataObjectType)
		: base(message, inner, metadataObjectType)
	{
		this.invalidPropertyName = ((invalidPropertyName != null) ? invalidPropertyName : "");
		this.metadataObjectName = ((metadataObjectName != null) ? metadataObjectName : "");
		if (GetType().Equals(typeof(InvalidMetadataPropertyException)))
		{
			LogEvent();
		}
	}

	/// <param name="info"></param>
	/// <param name="context"></param>
	protected InvalidMetadataPropertyException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
		invalidPropertyName = info.GetString("invalidPropertyName");
		metadataObjectName = info.GetString("metadataObjectName");
		if (GetType().Equals(typeof(InvalidMetadataPropertyException)))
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
		info.AddValue("invalidPropertyName", invalidPropertyName);
		info.AddValue("metadataObjectName", metadataObjectName);
	}

	public override string ToString()
	{
		if (!base.HasExplicitMessage)
		{
			string text = ((base.MetadataObjectType != null) ? base.MetadataObjectType.Name : StringResourceManager.GetString(LocStringId.ApplicationRegistry_MetadataException_MetadataObject));
			string text2 = string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_InvalidMetadataPropertyException_DefaultMessage), new object[3] { MetadataObjectName, text, InvalidPropertyName });
			text2 = text2 + "\nStack Trace: " + StackTrace + "\n";
			if (base.InnerException != null)
			{
				text2 += "\n------------------------\n";
				text2 += "Inner Exception: \n";
				text2 = text2 + base.InnerException.ToString() + "\n";
			}
			return text2;
		}
		return base.ToString();
	}
}
