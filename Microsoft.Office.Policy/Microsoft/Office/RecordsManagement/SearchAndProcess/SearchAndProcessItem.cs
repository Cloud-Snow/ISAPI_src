using System;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Xml.Serialization;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Security;

namespace Microsoft.Office.RecordsManagement.SearchAndProcess;

/// <summary>Represents the search and process operation that you want to execute, and includes a method to initiate the operation.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class SearchAndProcessItem : SearchParameters
{
	private string m_strSearchApp;

	private string m_strClassName;

	private string m_strAssemblyName;

	private string[] m_rgstrArgs;

	private string m_strDisplayName;

	private string m_strUsers;

	private short m_sResultsRequested = short.MaxValue;

	/// <summary>Specifies the search application to use for the search operation.</summary>
	/// <returns>A string that represents the name of the search application to use for the search operation.</returns>
	public string SearchApplication
	{
		get
		{
			return m_strSearchApp;
		}
		set
		{
			m_strSearchApp = value;
		}
	}

	/// <summary>Gets or sets the name of the class that implements the IProcess interface. This class is used to process each item returned by the search.</summary>
	/// <returns>A string that represents the name of the class in the assembly.</returns>
	public string ClassName
	{
		get
		{
			return m_strClassName;
		}
		set
		{
			m_strClassName = value;
		}
	}

	/// <summary>Gets or sets the name of the assembly that contains the class which implements the IProcess interface. This class is used to process each item returned by the search.</summary>
	/// <returns>A string that represents the fully qualified name of the assembly.</returns>
	public string AssemblyName
	{
		get
		{
			return m_strAssemblyName;
		}
		set
		{
			m_strAssemblyName = value;
		}
	}

	/// <summary>Gets or sets any optional arguments to pass to the process assembly and class.</summary>
	/// <returns>A string array that represents the optional arguments to pass to the process assembly and class.</returns>
	public string[] MethodArgs
	{
		get
		{
			return m_rgstrArgs;
		}
		set
		{
			m_rgstrArgs = value;
		}
	}

	/// <summary>Gets or sets the name displayed on the e-mail report for this search and process job.</summary>
	/// <returns>A string that represents the name displayed on the e-mail report for this search and process job.</returns>
	public string DisplayName
	{
		get
		{
			return m_strDisplayName;
		}
		set
		{
			m_strDisplayName = value;
		}
	}

	/// <summary>Gets or sets a list of the e-mail addresses of the users to send a report to by e-mail on the search and process job results.</summary>
	/// <returns>A string that represents a semicolon-delimited list of the e-mail addresses.</returns>
	public string UsersToNotify
	{
		get
		{
			return m_strUsers;
		}
		set
		{
			m_strUsers = value;
		}
	}

	/// <summary>Gets or sets the number of search results requested for this query.</summary>
	/// <returns>A short value that indicates the number of search results requested for this query. </returns>
	public short ResultsRequested
	{
		get
		{
			return m_sResultsRequested;
		}
		set
		{
			m_sResultsRequested = value;
		}
	}

	/// <summary>Gets the name of the assembly to call to process each item returned by the search.</summary>
	/// <returns>A string that represents the fully qualified name of the assembly.</returns>
	public static string GetAssemblyName()
	{
		return Utility.PolicyAssemblyFullyQualifiedName;
	}

	/// <summary>Adds the search and process job to the Microsoft Office SharePoint Server 2007 master timer job.</summary>
	/// <returns>A GUID that represents the GUID of the timer job created for this request.</returns>
	/// <param name="web">The site on which the search and process operation is to be run.</param>
	/// <param name="schedule">The date and time when you want the search and process operation to run.</param>
	/// <param name="gParentId">A GUID that identifies the parent of the work item.  </param>
	/// <param name="nItemId">A 32-bit integer that identifies a list item associated with the work item.  </param>
	/// <param name="fRememberWebId">true to set the web identifier; otherwise, false. </param>
	/// <param name="gItemGuid">A GUID that specifies a list item associated with the work item. Might return null if the work item was created without an SPListItemID (for example, an alerts work item). </param>
	/// <param name="gBatchId">A GUID that specifies a context identifier to the job work item engine. The value can vary depending on the job type; for example, for alerts it may store a user ID but for workflow it would store a workflow ID. </param>
	/// <param name="nUserId">The user on whose behalf the search and process operation is being performed.</param>
	[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
	[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
	public Guid Add(SPWeb web, DateTime schedule, Guid gParentId, int nItemId, bool fRememberWebId, Guid gItemUniqueId, Guid gBatchId, int nUserId)
	{
		if (!FHaveRequiredArgs() || web == null || gParentId == Guid.Empty)
		{
			throw new ArgumentException(Utility.GetResourceString(PolicyResourceManager.Ids.SearchAndProcess_MissingProps));
		}
		XmlSerializer xmlSerializer = new XmlSerializer(typeof(SearchAndProcessItem));
		StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		xmlSerializer.Serialize(stringWriter, this);
		SPSite site = web.Site;
		string strTextPayload = stringWriter.ToString();
		stringWriter.Dispose();
		return site.AddWorkItem(Guid.NewGuid(), schedule, SearchAndProcessWIJD.SearchAndProcessWIType, web.ID, gParentId, nItemId, fRememberWebId, gItemUniqueId, gBatchId, nUserId, null, strTextPayload, Guid.Empty);
	}

	/// <summary>Deserializes the <see cref="T:Microsoft.Office.RecordsManagement.SearchAndProcess.SearchAndProcessItem" /> object.</summary>
	/// <returns>A string that represents the deserialized SearchAndProcessItem object.</returns>
	/// <param name="strSerialization">The deserialized SearchAndProcessItem object.</param>
	public static SearchAndProcessItem Deserialize(string strSerialization)
	{
		XmlSerializer xmlSerializer = new XmlSerializer(typeof(SearchAndProcessItem));
		StringReader stringReader = new StringReader(strSerialization);
		SearchAndProcessItem result = (SearchAndProcessItem)xmlSerializer.Deserialize(stringReader);
		stringReader.Dispose();
		return result;
	}

	private bool FHaveRequiredArgs()
	{
		if (ClassName != null && AssemblyName != null && base.KeywordQuery != null)
		{
			return SearchApplication != null;
		}
		return false;
	}

	public static void RegisterSearchEngine(string strName, string strAssembly, string strClass, SPWebApplication webApplication)
	{
		SearchAndProcessUtilities.RegisterSearchEngine(strName, strAssembly, strClass, webApplication);
	}

	public static void UnregisterSearchEngine(SPWebApplication webApplication)
	{
		SearchAndProcessUtilities.UnregisterSearchEngine(webApplication);
	}

	/// <summary>Constructs a new <see cref="T:Microsoft.Office.RecordsManagement.SearchAndProcess.SearchAndProcessItem" /> object.</summary>
	public SearchAndProcessItem()
	{
	}

	/// <summary>Constructs a new <see cref="T:Microsoft.Office.RecordsManagement.SearchAndProcess.SearchAndProcessItem" /> object.</summary>
	/// <param name="strKeywordQuery">The keyword query for the search operation.</param>
	/// <param name="strSearchApp">The search application to use for the search operation.</param>
	/// <param name="strAssemblyName">The name of the assembly to call to process each item returned by the search.</param>
	/// <param name="strClassName">The name of the class within the assembly to call to process each item returned by the search.</param>
	public SearchAndProcessItem(string strKeywordQuery, string strSearchApp, string strAssemblyName, string strClassName)
	{
		base.KeywordQuery = strKeywordQuery;
		SearchApplication = strSearchApp;
		AssemblyName = strAssemblyName;
		ClassName = strClassName;
	}
}
