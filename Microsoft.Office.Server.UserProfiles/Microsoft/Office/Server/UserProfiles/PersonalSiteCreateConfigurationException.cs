using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.Server.UserProfiles;

/// <summary>Represents an exception that is thrown when an attempt to create and configure a personal site fails.</summary>
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
public class PersonalSiteCreateConfigurationException : PersonalSiteCreateException
{
	/// <summary>Indicates the type of failure that occurs during an attempt to create and configure a personal site. </summary>
	public enum ErrorType
	{
		/// <summary>An unknown error.</summary>
		Unknown,
		/// <summary>A language pack is not installed.</summary>
		LanguageNotInstalled,
		/// <summary>A managed path does not exist.</summary>
		ManagedPathNotExist,
		/// <summary>A self service site creation setting is not enabled.</summary>
		SelfServiceSiteCreationNotEnabled
	}

	private ErrorType m_errorType;

	/// <summary>Gets the type of failure that occurs during an attempt to create and configure a personal site.</summary>
	/// <returns>The type of failure that occurs.</returns>
	public ErrorType Error => m_errorType;

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PersonalSiteCreateConfigurationException" /> class.  </summary>
	public PersonalSiteCreateConfigurationException()
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PersonalSiteCreateConfigurationException" /> class.</summary>
	/// <param name="errorType">Type of error that occurs.</param>
	public PersonalSiteCreateConfigurationException(ErrorType errorType)
	{
		m_errorType = errorType;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PersonalSiteCreateConfigurationException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	public PersonalSiteCreateConfigurationException(string msg)
		: base(msg)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PersonalSiteCreateConfigurationException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="errorType">Type of failure that occurs.</param>
	public PersonalSiteCreateConfigurationException(string msg, ErrorType errorType)
		: base(msg)
	{
		m_errorType = errorType;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PersonalSiteCreateConfigurationException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="e">Inner exception that is the cause of this exception.</param>
	public PersonalSiteCreateConfigurationException(string msg, Exception e)
		: base(msg, e)
	{
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PersonalSiteCreateConfigurationException" /> class.</summary>
	/// <param name="msg">An error message that explains the reason for the exception, or an empty string.</param>
	/// <param name="e">Inner exception that is the cause of this exception.</param>
	/// <param name="errorType">Type of failure that occurs.</param>
	public PersonalSiteCreateConfigurationException(string msg, Exception e, ErrorType errorType)
		: base(msg, e)
	{
		m_errorType = errorType;
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.Office.Server.UserProfiles.PersonalSiteCreateConfigurationException" /> class.</summary>
	/// <param name="i">Data needed to serialize or deserialize an object.</param>
	/// <param name="c">Source and destination of a given serialized stream, which provides an additional caller-defined context.</param>
	protected PersonalSiteCreateConfigurationException(SerializationInfo i, StreamingContext c)
		: base(i, c)
	{
	}
}
