using System;
using System.Runtime.Serialization;
using System.Security.Permissions;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.Search.Query;

/// <summary>Contains information about a keyword.</summary>
[DataContract(Namespace = "http://www.microsoft.com/sharepoint/search/KnownTypes/2008/08")]
[Obsolete("This class is obsolete.")]
[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
public sealed class KeywordInformation
{
	private string m_Keyword;

	private string m_Definition;

	/// <summary>Gets or sets the keyword term.</summary>
	/// <returns>A string containing the keyword term.</returns>
	[DataMember]
	public string Keyword
	{
		get
		{
			return m_Keyword;
		}
		set
		{
			m_Keyword = value;
		}
	}

	/// <summary>Gets or sets the keyword's definition.</summary>
	/// <returns>A string containing the definition text.</returns>
	[DataMember]
	public string Definition
	{
		get
		{
			return m_Definition;
		}
		set
		{
			m_Definition = value;
		}
	}

	/// <summary>Initializes a new instance of the <see cref="T:Microsoft.SharePoint.Search.Query.KeywordInformation" /> class.</summary>
	public KeywordInformation()
	{
		m_Keyword = string.Empty;
		m_Definition = string.Empty;
	}
}
