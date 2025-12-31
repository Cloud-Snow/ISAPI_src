using System;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.Administration;

/// <summary>This exception is thrown if you try to create a metadata object and an object with the same name already exists in the Business Data Catalog. </summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class DuplicateMetadataObjectException : MetadataException
{
	private string duplicateFieldName = StringResourceManager.GetString(LocStringId.ApplicationRegistry_MetadataException_Unknown);

	private string duplicateMetadataObjectName = StringResourceManager.GetString(LocStringId.ApplicationRegistry_MetadataException_Unknown);

	/// <summary>Represents the duplicate field name.</summary>
	public string DuplicateFieldName
	{
		get
		{
			return duplicateFieldName;
		}
		set
		{
			duplicateFieldName = value;
		}
	}

	/// <summary>Represents the duplicate metadata object name.</summary>
	public string DuplicateMetadataObjectName
	{
		get
		{
			return duplicateMetadataObjectName;
		}
		set
		{
			duplicateMetadataObjectName = value;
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
				return string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_DuplicateMetadataObjectException_DefaultMessageAdmin), new object[3] { text, DuplicateMetadataObjectName, DuplicateFieldName });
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

	/// <param name="DuplicateMetadataObjectName"></param>
	/// <param name="DuplicateFieldName"></param>
	/// <param name="metadataObjectType"></param>
	public DuplicateMetadataObjectException(string DuplicateMetadataObjectName, string DuplicateFieldName, Type metadataObjectType)
		: base(metadataObjectType)
	{
		Initialize(DuplicateMetadataObjectName, DuplicateFieldName, metadataObjectType);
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
	/// <param name="DuplicateMetadataObjectName"></param>
	/// <param name="DuplicateFieldName"></param>
	/// <param name="metadataObjectType"></param>
	public DuplicateMetadataObjectException(string message, string DuplicateMetadataObjectName, string DuplicateFieldName, Type metadataObjectType)
		: base(message, metadataObjectType)
	{
		Initialize(DuplicateMetadataObjectName, DuplicateFieldName, metadataObjectType);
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
	/// <param name="DuplicateMetadataObjectName"></param>
	/// <param name="DuplicateFieldName"></param>
	/// <param name="metadataObjectType"></param>
	public DuplicateMetadataObjectException(string message, Exception inner, string DuplicateMetadataObjectName, string DuplicateFieldName, Type metadataObjectType)
		: base(message, inner, metadataObjectType)
	{
		Initialize(DuplicateMetadataObjectName, DuplicateFieldName, metadataObjectType);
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
		DuplicateMetadataObjectName = info.GetString("DuplicateMetadataObjectName");
		DuplicateFieldName = info.GetString("DuplicateFieldName");
		if (GetType().Equals(typeof(DuplicateMetadataObjectException)))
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
		info.AddValue("DuplicateMetadataObjectName", DuplicateMetadataObjectName);
		info.AddValue("DuplicateFieldName", DuplicateFieldName);
	}

	public override string ToString()
	{
		if (!base.HasExplicitMessage)
		{
			string text = ((base.MetadataObjectType != null) ? base.MetadataObjectType.Name : "MetadataObject");
			string text2 = "The " + text + " with Name '" + DuplicateMetadataObjectName + "' has an Duplicate value in Field '" + DuplicateFieldName + "'.";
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

	/// <param name="DuplicateMetadataObjectName"></param>
	/// <param name="DuplicateFieldName"></param>
	/// <param name="metadataObjectType"></param>
	protected void Initialize(string DuplicateMetadataObjectName, string DuplicateFieldName, Type metadataObjectType)
	{
		if (!string.IsNullOrEmpty(DuplicateFieldName))
		{
			this.DuplicateFieldName = DuplicateFieldName;
		}
		if (!string.IsNullOrEmpty(DuplicateMetadataObjectName))
		{
			this.DuplicateMetadataObjectName = DuplicateMetadataObjectName;
		}
		if (metadataObjectType != null)
		{
			base.MetadataObjectType = metadataObjectType;
		}
	}
}
