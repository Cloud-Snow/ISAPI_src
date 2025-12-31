using System;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Portal.WebControls;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.ApplicationRegistry.MetadataModel;

/// <summary>This exception is thrown if the requested metadata object cannot be found in the Business Data Catalog.</summary>
[Obsolete("O12 Application Registry API is deprecated. Please use BusinessData.", false)]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class MetadataObjectNotFoundException : MetadataException
{
	private string searchCriteria = StringResourceManager.GetString(LocStringId.ApplicationRegistry_MetadataException_Unknown);

	/// <summary>Represents the criteria used to search for the metadata object.</summary>
	public string SearchCriteria
	{
		get
		{
			return searchCriteria;
		}
		set
		{
			searchCriteria = value;
		}
	}

	public override string Message
	{
		get
		{
			if (!base.HasExplicitMessage)
			{
				string text = ((base.MetadataObjectType != null) ? base.MetadataObjectType.Name : StringResourceManager.GetString(LocStringId.ApplicationRegistry_MetadataException_MetadataObject));
				return string.Format(CultureInfo.CurrentCulture, StringResourceManager.GetString(LocStringId.ApplicationRegistry_MetadataObjectNotFoundException_DefaultMessage), new object[2] { text, SearchCriteria });
			}
			return base.Message;
		}
	}

	public MetadataObjectNotFoundException()
	{
		if (GetType().Equals(typeof(MetadataObjectNotFoundException)))
		{
			LogEvent();
		}
	}

	/// <param name="metadataObjectType"></param>
	/// <param name="searchCriteria"></param>
	public MetadataObjectNotFoundException(Type metadataObjectType, string searchCriteria)
		: base(metadataObjectType)
	{
		this.searchCriteria = searchCriteria;
		if (GetType().Equals(typeof(MetadataObjectNotFoundException)))
		{
			LogEvent();
		}
	}

	/// <param name="message"></param>
	public MetadataObjectNotFoundException(string message)
		: base(message)
	{
		if (GetType().Equals(typeof(MetadataObjectNotFoundException)))
		{
			LogEvent();
		}
	}

	/// <param name="message"></param>
	/// <param name="metadataObjectType"></param>
	/// <param name="searchCriteria"></param>
	public MetadataObjectNotFoundException(string message, Type metadataObjectType, string searchCriteria)
		: base(message, metadataObjectType)
	{
		this.searchCriteria = searchCriteria;
		if (GetType().Equals(typeof(MetadataObjectNotFoundException)))
		{
			LogEvent();
		}
	}

	/// <param name="message"></param>
	/// <param name="inner"></param>
	public MetadataObjectNotFoundException(string message, Exception inner)
		: base(message, inner)
	{
		if (GetType().Equals(typeof(MetadataObjectNotFoundException)))
		{
			LogEvent();
		}
	}

	/// <param name="message"></param>
	/// <param name="inner"></param>
	/// <param name="metadataObjectType"></param>
	/// <param name="searchCriteria"></param>
	public MetadataObjectNotFoundException(string message, Exception inner, Type metadataObjectType, string searchCriteria)
		: base(message, inner, metadataObjectType)
	{
		this.searchCriteria = searchCriteria;
		if (GetType().Equals(typeof(MetadataObjectNotFoundException)))
		{
			LogEvent();
		}
	}

	/// <param name="info"></param>
	/// <param name="context"></param>
	protected MetadataObjectNotFoundException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
		if (info != null)
		{
			searchCriteria = info.GetString("metadataObjectNotFoundSearchCriteriaId");
		}
		if (GetType().Equals(typeof(MetadataObjectNotFoundException)))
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
		info?.AddValue("metadataObjectNotFoundSearchCriteriaId", searchCriteria);
	}

	public override string ToString()
	{
		if (!base.HasExplicitMessage)
		{
			string text = ((base.MetadataObjectType != null) ? base.MetadataObjectType.Name : "MetadataObject");
			string text2 = text + " could not be found by " + searchCriteria;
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
