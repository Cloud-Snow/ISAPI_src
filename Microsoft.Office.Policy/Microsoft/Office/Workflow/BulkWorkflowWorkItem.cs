using System;
using System.Collections.Specialized;
using System.Globalization;
using System.IO;
using System.Security.Permissions;
using System.Xml.Serialization;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.Office.Workflow;

/// <summary>An individual bulk workflow work item.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class BulkWorkflowWorkItem
{
	private static char[] s_rgstrEqualSplit = new char[1] { '=' };

	private static char[] s_rgstrAndSplit = new char[1] { '&' };

	private string m_strQueryString;

	private string m_strFormData;

	private string m_strUsersToNotify;

	private Guid m_gWorkflowTemplateId;

	private int m_nTaskType;

	/// <summary>Gets or sets the QueryString values that are used during bulk workflow processing.</summary>
	/// <returns>A string that contains the name and value pair for each QueryString variable.</returns>
	public string QueryString
	{
		get
		{
			return m_strQueryString;
		}
		set
		{
			m_strQueryString = value;
		}
	}

	/// <summary>Gets or sets the workflow initialization and association form data that is used during bulk workflow processing.</summary>
	/// <returns>A string that represents the form data.</returns>
	public string FormData
	{
		get
		{
			return m_strFormData;
		}
		set
		{
			m_strFormData = value;
		}
	}

	/// <summary>Gets or sets the string value that contains the list of users to notify by e-mail during bulk workflow processing.</summary>
	/// <returns>A string value that contains a list of users.</returns>
	public string UsersToNotify
	{
		get
		{
			return m_strUsersToNotify;
		}
		set
		{
			m_strUsersToNotify = value;
		}
	}

	/// <summary>Gets or sets the workflow template identifier (ID) that is used during bulk workflow processing.</summary>
	/// <returns>A GUID that represents a workflow template.</returns>
	public Guid WorkflowTemplateId
	{
		get
		{
			return m_gWorkflowTemplateId;
		}
		set
		{
			m_gWorkflowTemplateId = value;
		}
	}

	/// <summary>Gets or sets the type of workflow task that are processed by the bulk workflow process.</summary>
	/// <returns>An integer value that represents a workflow task type identifier (ID).</returns>
	public int TaskType
	{
		get
		{
			return m_nTaskType;
		}
		set
		{
			m_nTaskType = value;
		}
	}

	/// <summary>Adds a work item to the list of work items that are processed by the bulk workflow.</summary>
	/// <returns>A GUID that represents the work item added to the collection of work items in the bulk workflow.</returns>
	/// <param name="web">A URL that represents an SPWeb object.</param>
	/// <param name="schedule">A DateTime object that contains the time that the work item is scheduled to execute.</param>
	/// <param name="gParentId">A GUID that represents the workflow's parent container.</param>
	/// <param name="nItemId">An integer that represents the work item that is added for bulk work processing.</param>
	/// <param name="fRememberWebId">A Boolean value that indicates that the Web identifier (ID) must be inserted into the properties of the work item while the collection is being processed by the bulk workflow processing. </param>
	/// <param name="gItemGuid">A GUID that represents the workflow work item.</param>
	/// <param name="gBatchId">A GUID that represents the bulk workflow batch.</param>
	/// <param name="nUserId">An integer that represents the user who owns the workflow item.</param>
	[PermissionSet(SecurityAction.InheritanceDemand, Name = "FullTrust")]
	[PermissionSet(SecurityAction.LinkDemand, Name = "FullTrust")]
	public Guid Add(SPWeb web, DateTime schedule, Guid gParentId, int nItemId, bool fRememberWebId, Guid gItemUniqueId, Guid gBatchId, int nUserId)
	{
		if (!FHaveRequiredArgs() || web == null || gParentId == Guid.Empty)
		{
			throw new ArgumentException(Utility.GetResourceString(PolicyResourceManager.Ids.BulkWorkflowWIJD_MissingProps));
		}
		XmlSerializer xmlSerializer = new XmlSerializer(typeof(BulkWorkflowWorkItem));
		StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		xmlSerializer.Serialize(stringWriter, this);
		SPSite site = web.Site;
		string strTextPayload = stringWriter.ToString();
		stringWriter.Dispose();
		return site.AddWorkItem(Guid.NewGuid(), schedule, BulkWorkflowWIJD.BulkWorkflowWIType, web.ID, gParentId, nItemId, fRememberWebId, gItemUniqueId, gBatchId, nUserId, null, strTextPayload, Guid.Empty);
	}

	/// <summary>A collection of name and value pairs that are contained in the QueryString object.</summary>
	/// <returns>A NameValueCollection that contains the name and value pairs that are included in the QueryString object.</returns>
	public NameValueCollection GetQueryString()
	{
		if (string.IsNullOrEmpty(m_strQueryString))
		{
			return null;
		}
		NameValueCollection nameValueCollection = new NameValueCollection();
		string[] array = m_strQueryString.Split(s_rgstrAndSplit);
		string[] array2 = array;
		foreach (string text in array2)
		{
			string[] array3 = text.Split(s_rgstrEqualSplit);
			if (array3.Length == 2)
			{
				if (array3[0].ToLower(CultureInfo.InvariantCulture).Equals("source"))
				{
					nameValueCollection.Add(array3[0], SPHttpUtility.UrlKeyValueDecode(array3[1]));
				}
				else
				{
					nameValueCollection.Add(array3[0], array3[1]);
				}
			}
		}
		return nameValueCollection;
	}

	/// <summary>Deserializes the schema of the work item into a string value that is used during bulk workflow processing.</summary>
	/// <returns>A BulkWorkflowWorkItem that is processed during bulk workflow processing.</returns>
	/// <param name="strSerialization">A string value that contains the work item schema.</param>
	public static BulkWorkflowWorkItem Deserialize(string strSerialization)
	{
		XmlSerializer xmlSerializer = new XmlSerializer(typeof(BulkWorkflowWorkItem));
		StringReader stringReader = new StringReader(strSerialization);
		BulkWorkflowWorkItem result = (BulkWorkflowWorkItem)xmlSerializer.Deserialize(stringReader);
		stringReader.Dispose();
		return result;
	}

	private bool FHaveRequiredArgs()
	{
		if (!string.IsNullOrEmpty(m_strQueryString) && !string.IsNullOrEmpty(m_strFormData))
		{
			return m_gWorkflowTemplateId != Guid.Empty;
		}
		return false;
	}

	/// <summary>Initializes a new instance of the BulkWorkflowWorkItem class</summary>
	public BulkWorkflowWorkItem()
	{
	}

	/// <summary>Initializes a new instance of the BulkWorkflowWorkItem class.</summary>
	/// <param name="strFormData">A string value that contains data from the workflow initiation form.</param>
	/// <param name="nvcQueryString">A name value collection that is contained in the query string.</param>
	/// <param name="gWorkflowTemplateId">A GUID that represents the workflow template identifier (ID).</param>
	/// <param name="nTaskType">Type of workflow task that is associated with this workflow.</param>
	public BulkWorkflowWorkItem(string strFormData, NameValueCollection nvcQueryString, Guid gWorkflowTemplateId, int nTaskType)
	{
		m_strFormData = strFormData;
		m_strQueryString = ((nvcQueryString == null) ? string.Empty : nvcQueryString.ToString());
		m_gWorkflowTemplateId = gWorkflowTemplateId;
		m_nTaskType = nTaskType;
	}
}
