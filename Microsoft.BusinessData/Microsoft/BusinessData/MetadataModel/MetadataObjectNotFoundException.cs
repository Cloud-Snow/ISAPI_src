using System;
using System.Globalization;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.BusinessData.Infrastructure;

namespace Microsoft.BusinessData.MetadataModel;

/// <summary>Represents the exception thrown if the requested metadata object cannot be found in the Business Data Catalog.</summary>
[DataContract]
[Serializable]
public class MetadataObjectNotFoundException : MetadataException
{
	[DataMember]
	private string searchCriteria = "";

	/// <summary>Returns the exception search criteria.</summary>
	/// <returns>The search criteria.</returns>
	public string SearchCriteria
	{
		get
		{
			if (string.IsNullOrEmpty(searchCriteria) && ExceptionHelper != null)
			{
				searchCriteria = ExceptionHelper.GetLocalizedMessage(StandardExceptionMessageTags.UnknownLiteral);
			}
			return searchCriteria;
		}
		set
		{
			searchCriteria = value;
		}
	}

	/// <summary>Returns the exception message string.</summary>
	/// <returns>The exception message.</returns>
	public override string Message
	{
		get
		{
			if (!base.HasExplicitMessage && ExceptionHelper != null)
			{
				string text = ((base.MetadataObjectType != null) ? base.MetadataObjectType.Name : ExceptionHelper.GetLocalizedMessage(StandardExceptionMessageTags.MetadataObjectLiteral));
				return string.Format(CultureInfo.CurrentCulture, ExceptionHelper.GetLocalizedMessage(StandardExceptionMessageTags.MetadataObjectNotFoundException), new object[2] { text, SearchCriteria });
			}
			return base.Message;
		}
	}

	/// <summary>Initializes a new instance of the class.</summary>
	public MetadataObjectNotFoundException()
	{
		if (GetType().Equals(typeof(MetadataObjectNotFoundException)))
		{
			LogEvent();
		}
	}

	/// <summary>Constructs a new instance of the class with a search criteria, a metadata object type, and an exception helper.</summary>
	/// <param name="metadataObjectType">The metadata object type.</param>
	/// <param name="searchCriteria">The metadata object type.</param>
	/// <param name="exh">The exception helper that assists in localization.</param>
	public MetadataObjectNotFoundException(Type metadataObjectType, string searchCriteria, IExceptionHelper exh)
		: base(metadataObjectType, exh)
	{
		this.searchCriteria = searchCriteria;
		if (GetType().Equals(typeof(MetadataObjectNotFoundException)))
		{
			LogEvent();
		}
	}

	/// <summary>Initializes a new instance of the class with a message.</summary>
	/// <param name="message">The message string.</param>
	public MetadataObjectNotFoundException(string message)
		: base(message)
	{
		if (GetType().Equals(typeof(MetadataObjectNotFoundException)))
		{
			LogEvent();
		}
	}

	/// <summary>Constructs a new instance of the class with a message, the metadata object type, the search criteria, and an exception helper.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="metadataObjectType">The metadata object type.</param>
	/// <param name="searchCriteria">The search criteria.</param>
	/// <param name="exh">The exception helper that assists in localization.</param>
	public MetadataObjectNotFoundException(string message, Type metadataObjectType, string searchCriteria, IExceptionHelper exh)
		: base(message, metadataObjectType, exh)
	{
		this.searchCriteria = searchCriteria;
		if (GetType().Equals(typeof(MetadataObjectNotFoundException)))
		{
			LogEvent();
		}
	}

	/// <summary>Constructs a new instance of the class with a message and the inner exception.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="inner">The inner exception that caused this exception.</param>
	public MetadataObjectNotFoundException(string message, Exception inner)
		: base(message, inner)
	{
		if (GetType().Equals(typeof(MetadataObjectNotFoundException)))
		{
			LogEvent();
		}
	}

	/// <summary>Constructs a new instance of the class with a message, the inner exception, the metadata object type, the search criteria, and an exception helper.</summary>
	/// <param name="message">The message string.</param>
	/// <param name="inner">The inner exception that caused this exception.</param>
	/// <param name="metadataObjectType">The metadata object type.</param>
	/// <param name="searchCriteria">The search criteria.</param>
	/// <param name="exh">The exception helper that assists in localization.</param>
	public MetadataObjectNotFoundException(string message, Exception inner, Type metadataObjectType, string searchCriteria, IExceptionHelper exh)
		: base(message, inner, metadataObjectType, exh)
	{
		this.searchCriteria = searchCriteria;
		if (GetType().Equals(typeof(MetadataObjectNotFoundException)))
		{
			LogEvent();
		}
	}

	/// <summary>Initializes a new instance of the class by using the serialization information and the streaming context.</summary>
	/// <param name="info">The serialization information.</param>
	/// <param name="context">The streaming context.</param>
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

	/// <summary>Constructs a new instance of the class with serialization information and streaming context.</summary>
	/// <param name="info">The serialization information.</param>
	/// <param name="context">The streaming context.</param>
	[SecurityPermission(SecurityAction.Demand, SerializationFormatter = true)]
	public override void GetObjectData(SerializationInfo info, StreamingContext context)
	{
		base.GetObjectData(info, context);
		info?.AddValue("metadataObjectNotFoundSearchCriteriaId", searchCriteria);
	}

	internal override void SetHResultOfException()
	{
		base.HResult = -2147221256;
	}

	/// <summary>Converts the object to a string.</summary>
	/// <returns>The object as a string.</returns>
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
