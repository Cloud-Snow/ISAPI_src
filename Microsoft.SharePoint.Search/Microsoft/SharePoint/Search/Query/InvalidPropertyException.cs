using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Query;

/// <summary>Represents the exception that is thrown when the search query contains a property that is not valid.</summary>
[Obsolete("This class is obsolete.")]
[Serializable]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class InvalidPropertyException : SearchQueryException, ISerializable
{
	private string m_strProperty;

	/// <summary>Gets the property name that triggered the <see cref="T:Microsoft.SharePoint.Search.Query.InvalidPropertyException" /> exception.</summary>
	/// <returns>A string containing the property name.</returns>
	public string Property => m_strProperty;

	internal InvalidPropertyException(string strProperty)
		: this(strProperty, StringResourceManager.GetString(LocStringId.SearchResults_InvalidPropertyExceptionMsg_Error))
	{
	}

	internal InvalidPropertyException(string strProperty, Exception innerEx)
		: base(StringResourceManager.GetString(LocStringId.SearchResults_InvalidPropertyExceptionMsg_Error), innerEx)
	{
		m_strProperty = strProperty;
	}

	internal InvalidPropertyException(string strProperty, string strMessage)
		: base(strMessage)
	{
		m_strProperty = strProperty;
	}

	internal InvalidPropertyException(string strProperty, string strMessage, Exception innerEx)
		: base(strMessage, innerEx)
	{
		m_strProperty = strProperty;
	}

	private InvalidPropertyException(SerializationInfo info, StreamingContext context)
		: base(info, context)
	{
		m_strProperty = (string)info.GetValue("property", typeof(string));
	}

	/// <param name="info"></param>
	/// <param name="context"></param>
	[SecurityPermission(SecurityAction.LinkDemand, Flags = SecurityPermissionFlag.SerializationFormatter)]
	void ISerializable.GetObjectData(SerializationInfo info, StreamingContext context)
	{
		info.AddValue("property", m_strProperty);
		base.GetObjectData(info, context);
	}

	/// <summary>Returns a string that represents the <see cref="InvalidPropertyException" /> object.</summary>
	public override string ToString()
	{
		if (m_strProperty == null)
		{
			return base.ToString();
		}
		return m_strProperty;
	}
}
