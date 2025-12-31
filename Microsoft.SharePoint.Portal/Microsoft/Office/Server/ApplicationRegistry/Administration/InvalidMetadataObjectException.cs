using System;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Administration;

/// <summary>This exception is thrown if the metadata object you are trying to access or create is invalid.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class InvalidMetadataObjectException : MetadataException
{
	private string invalidFieldName = StringResourceManager.GetString(LocStringId.ApplicationRegistry_MetadataException_Unknown);

	private uint invalidMetadataObjectId;

	private string invalidMetadataObjectName = StringResourceManager.GetString(LocStringId.ApplicationRegistry_MetadataException_Unknown);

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

	/// <summary>Represents the ID of the invalid metadata object.</summary>
	public uint InvalidMetadataObjectId
	{
		get
		{
			return invalidMetadataObjectId;
		}
		set
		{
			invalidMetadataObjectId = value;
		}
	}

	/// <summary>Represents the name of the invalid metadata object.</summary>
	public string InvalidMetadataObjectName
	{
		get
		{
			return invalidMetadataObjectName;
		}
		set
		{
			invalidMetadataObjectName = value;
		}
	}

	/// <summary>Represents the error message.</summary>
	public override string Message
	{
		get
		{
			if (!base.HasExplicitMessage)
			{
				string text = ((base.MetadataObjectType != null) ? base.MetadataObjectType.Name : StringResourceManager.GetString(LocStringId.ApplicationRegistry_MetadataException_MetadataObject));
				return string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_InvalidMetadataObjectException_DefaultMessage), text, InvalidMetadataObjectName, InvalidMetadataObjectId, InvalidFieldName);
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

	/// <param name="invalidMetadataObjectId"></param>
	/// <param name="invalidMetadataObjectName"></param>
	/// <param name="invalidFieldName"></param>
	/// <param name="metadataObjectType"></param>
	public InvalidMetadataObjectException(uint invalidMetadataObjectId, string invalidMetadataObjectName, string invalidFieldName, Type metadataObjectType)
		: base(metadataObjectType)
	{
		Initialize(invalidMetadataObjectId, invalidMetadataObjectName, invalidFieldName, metadataObjectType);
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
	/// <param name="invalidMetadataObjectId"></param>
	/// <param name="invalidMetadataObjectName"></param>
	/// <param name="invalidFieldName"></param>
	/// <param name="metadataObjectType"></param>
	public InvalidMetadataObjectException(string message, uint invalidMetadataObjectId, string invalidMetadataObjectName, string invalidFieldName, Type metadataObjectType)
		: base(message, metadataObjectType)
	{
		Initialize(invalidMetadataObjectId, invalidMetadataObjectName, invalidFieldName, metadataObjectType);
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
	/// <param name="invalidMetadataObjectId"></param>
	/// <param name="invalidMetadataObjectName"></param>
	/// <param name="invalidFieldName"></param>
	/// <param name="metadataObjectType"></param>
	public InvalidMetadataObjectException(string message, Exception inner, uint invalidMetadataObjectId, string invalidMetadataObjectName, string invalidFieldName, Type metadataObjectType)
		: base(message, inner, metadataObjectType)
	{
		Initialize(invalidMetadataObjectId, invalidMetadataObjectName, invalidFieldName, metadataObjectType);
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
		invalidMetadataObjectId = info.GetUInt32("invalidMetadataObjectId");
		invalidMetadataObjectName = info.GetString("invalidMetadataObjectName");
		invalidFieldName = info.GetString("invalidFieldName");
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
		info.AddValue("invalidMetadataObjectId", invalidMetadataObjectId);
		info.AddValue("invalidMetadataObjectName", invalidMetadataObjectName);
		info.AddValue("invalidFieldName", invalidFieldName);
	}

	public override string ToString()
	{
		if (!base.HasExplicitMessage)
		{
			string text = ((base.MetadataObjectType != null) ? base.MetadataObjectType.Name : "MetadataObject");
			string text2 = "The " + text + " with Name '" + invalidMetadataObjectName + "' and Id '" + invalidMetadataObjectId + "' has an invalid value in Field '" + InvalidFieldName + "'.";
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

	/// <param name="invalidMetadataObjectId"></param>
	/// <param name="invalidMetadataObjectName"></param>
	/// <param name="invalidFieldName"></param>
	/// <param name="metadataObjectType"></param>
	protected void Initialize(uint invalidMetadataObjectId, string invalidMetadataObjectName, string invalidFieldName, Type metadataObjectType)
	{
		if (invalidMetadataObjectId != 0)
		{
			InvalidMetadataObjectId = invalidMetadataObjectId;
		}
		if (!string.IsNullOrEmpty(invalidFieldName))
		{
			InvalidFieldName = invalidFieldName;
		}
		if (!string.IsNullOrEmpty(invalidMetadataObjectName))
		{
			InvalidMetadataObjectName = invalidMetadataObjectName;
		}
		if (metadataObjectType != null)
		{
			base.MetadataObjectType = metadataObjectType;
		}
	}
}
