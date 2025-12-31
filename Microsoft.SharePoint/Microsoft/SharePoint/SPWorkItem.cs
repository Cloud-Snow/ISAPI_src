using System;
using System.Security.Permissions;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Provides properties that control the characteristics and behaviors of work item object instances. This class is used in conjunction with the <see cref="T:Microsoft.SharePoint.SPWorkItemCollection" /> class.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public sealed class SPWorkItem
{
	private bool m_bDataInitialized;

	private bool m_bDeleted;

	private uint m_index;

	private object[,] m_arrData;

	private bool[] m_createdProp = new bool[15];

	private bool[] m_updatedProp = new bool[15];

	private DateTime m_deliveryDate;

	private Guid m_type;

	private Guid m_subType;

	private Guid m_id;

	private Guid m_siteId;

	private Guid m_parentId;

	private Guid m_batchId;

	private Guid m_itemGuid;

	private Guid m_webId;

	private DateTime m_created;

	private byte[] m_binaryPayload;

	private string m_textPayload;

	private object m_hydratedPayload;

	private SPWorkItemCollection m_workItems;

	private Guid m_workItemIdToFetch = Guid.Empty;

	/// <summary>Gets or sets a DateTime value specifying SQL Server time when the work item is picked off the priority queue for processing.</summary>
	/// <returns>Returns a DateTime value representing the SQL time.</returns>
	public DateTime DeliveryDate
	{
		get
		{
			if (!m_createdProp[0])
			{
				m_deliveryDate = retrieveSchemaDateTime(SPWorkItemCollection.Schema.DeliveryDate);
			}
			return m_deliveryDate;
		}
		set
		{
			SetUpdated(SPWorkItemCollection.Schema.DeliveryDate);
			m_deliveryDate = value;
		}
	}

	/// <summary>Gets the globally unique identifier (GUID) that specifies the work item type for <see cref="T:Microsoft.SharePoint.SPWorkItem" /> objects.</summary>
	/// <returns>Returns a GUID that specifies a work item type.</returns>
	public Guid Type
	{
		get
		{
			if (!m_createdProp[1])
			{
				m_type = retrieveSchemaGuid(SPWorkItemCollection.Schema.Type);
			}
			return m_type;
		}
	}

	public Guid SubType
	{
		get
		{
			if (!m_createdProp[2])
			{
				m_subType = retrieveSchemaGuid(SPWorkItemCollection.Schema.SubType);
			}
			return m_subType;
		}
	}

	/// <summary>Unique identifier of the work item.</summary>
	/// <returns>Returns a globally unique identifier (GUID) for the work item.</returns>
	public Guid Id
	{
		get
		{
			if (!m_bDataInitialized && m_workItemIdToFetch != Guid.Empty)
			{
				return m_workItemIdToFetch;
			}
			if (!m_createdProp[3])
			{
				m_id = retrieveSchemaGuid(SPWorkItemCollection.Schema.Id);
			}
			return m_id;
		}
	}

	/// <summary>A globally unique identifier (GUID) specifying a Web site associated with an <see cref="T:Microsoft.SharePoint.SPWorkItem" /> object. This is an optional property, used for working with <see cref="T:Microsoft.SharePoint.SPSite" /> objects</summary>
	/// <returns>Returns a GUID that specifies a related site.</returns>
	public Guid SiteId
	{
		get
		{
			if (!m_createdProp[4])
			{
				m_siteId = retrieveSchemaGuid(SPWorkItemCollection.Schema.SiteId);
			}
			return m_siteId;
		}
	}

	/// <summary>A globally unique identifier (GUID) that specifies a user-defined parent, or ancester, object appropriate to scope the data object that is correlated with the work item.</summary>
	/// <returns>Returns a GUID specifying a parent object.</returns>
	public Guid ParentId
	{
		get
		{
			if (!m_createdProp[5])
			{
				m_parentId = retrieveSchemaGuid(SPWorkItemCollection.Schema.ParentId);
			}
			return m_parentId;
		}
	}

	/// <summary>Gets the item ID of a list item when a work item must be correlated with a specific list item. This is an optional property, used for working with list items.</summary>
	/// <returns>Returns the item ID for a list item associated with a work item object.</returns>
	public int ItemId => (int)retrieveSchema(SPWorkItemCollection.Schema.ItemId);

	/// <summary>Gets a unique identifier (GUID) that identifies a specified group of SPWorkItem objects that are most logically processed (for performance) as a contiguous batch. For workflow events, the <see cref="P:Microsoft.SharePoint.Workflow.SPWorkflow.InstanceId" /> value is used as the BatchId property for their respective work item instances.</summary>
	public Guid BatchId
	{
		get
		{
			if (!m_createdProp[7])
			{
				m_batchId = retrieveSchemaGuid(SPWorkItemCollection.Schema.BatchId);
			}
			return m_batchId;
		}
	}

	/// <summary>Provides a globally unique identifier (GUID) of a list item when a work item must be correlated with a specific list item. This is an optional property that is used when working with list items.</summary>
	/// <returns>Returns a GUID for a list item associated with an <see cref="T:Microsoft.SharePoint.SPWorkItem" /> object.</returns>
	public Guid ItemGuid
	{
		get
		{
			if (!m_createdProp[8])
			{
				m_itemGuid = retrieveSchemaGuid(SPWorkItemCollection.Schema.ItemGuid);
			}
			return m_itemGuid;
		}
	}

	/// <summary>Gets a globally unique identifier (GUID) that identifies a Web site that is associated with an <see cref="T:Microsoft.SharePoint.SPWorkItem" /> object. This is an optional property, used for working with <see cref="T:Microsoft.SharePoint.SPWeb" /> objects</summary>
	/// <returns>Returns a GUID that identifies a Web site associated with the work item.</returns>
	public Guid WebId
	{
		get
		{
			if (!m_createdProp[9])
			{
				m_webId = retrieveSchemaGuid(SPWorkItemCollection.Schema.WebId);
			}
			return m_webId;
		}
	}

	/// <summary>Gets an integer specifying the ID of the user who created the <see cref="T:Microsoft.SharePoint.SPWorkItem" /> object instance.</summary>
	/// <returns>Returns an integer that identifies the user who created the work item.</returns>
	public int UserId => (int)retrieveSchema(SPWorkItemCollection.Schema.UserId);

	/// <summary>Gets a DateTime value specifying when the work item entered the workflow priority queue on the database. In the event of a failure in processing a work item, this value is reset to the system time of the failure.</summary>
	/// <returns>Returns a DateTime value representing the time that a work item entered the workflow priority queue.</returns>
	public DateTime Created
	{
		get
		{
			if (!m_createdProp[11])
			{
				m_created = retrieveSchemaDateTime(SPWorkItemCollection.Schema.Created);
			}
			return m_created;
		}
	}

	public byte[] BinaryPayload
	{
		get
		{
			if (!m_createdProp[12])
			{
				m_binaryPayload = retrieveSchema(SPWorkItemCollection.Schema.BinaryPayload) as byte[];
			}
			return m_binaryPayload;
		}
		set
		{
			SetUpdated(SPWorkItemCollection.Schema.BinaryPayload);
			m_binaryPayload = value;
		}
	}

	internal int BinaryPayloadSize
	{
		get
		{
			if (BinaryPayload != null)
			{
				return m_binaryPayload.Length;
			}
			return 0;
		}
	}

	/// <summary>Serves as a store for user-defined string data, such as SML, that is associated with a work item.</summary>
	/// <returns>Returns a string representing content associated with the work item.</returns>
	public string TextPayload
	{
		get
		{
			if (!m_createdProp[13])
			{
				m_textPayload = (string)retrieveSchema(SPWorkItemCollection.Schema.TextPayload);
			}
			return m_textPayload;
		}
		set
		{
			SetUpdated(SPWorkItemCollection.Schema.TextPayload);
			m_textPayload = value;
		}
	}

	internal object HydratedPayload
	{
		get
		{
			return m_hydratedPayload;
		}
		set
		{
			m_hydratedPayload = value;
		}
	}

	/// <summary>Instance value returned from the <see cref="T:Microsoft.SharePoint.SPWorkItemStatus" /> enumeration that specifies the current processing status of the work item.</summary>
	/// <returns>Returns an enumeration value specifying the processing state of the work item object.NoneProcessing of the <see cref="T:Microsoft.SharePoint.SPWorkItem" /> object has not started.InProgressProcessing of the <see cref="T:Microsoft.SharePoint.SPWorkItem" /> object is in progress.CompletedProcessing of the <see cref="T:Microsoft.SharePoint.SPWorkItem" /> object has been completed.AllProcessing of the <see cref="T:Microsoft.SharePoint.SPWorkItem" /> object is either in the InProgress state or the Completed state.</returns>
	public SPWorkItemStatus InternalState => (SPWorkItemStatus)retrieveSchema(SPWorkItemCollection.Schema.InternalState);

	internal SPWorkItem(SPWorkItemCollection workItems, object[,] arrData, uint index)
	{
		if (workItems == null || arrData == null)
		{
			throw new ArgumentNullException();
		}
		m_arrData = arrData;
		m_index = index;
		m_bDataInitialized = true;
		m_workItems = workItems;
	}

	internal SPWorkItem(SPWorkItemCollection workItems, Guid workItemIdToFetch)
	{
		if (workItems == null || workItemIdToFetch == Guid.Empty)
		{
			throw new ArgumentNullException();
		}
		m_workItems = workItems;
		m_workItemIdToFetch = workItemIdToFetch;
	}

	internal void SetUpdated(SPWorkItemCollection.Schema schemaIndex)
	{
		if (!m_bDataInitialized)
		{
			FetchData();
		}
		m_createdProp[(int)schemaIndex] = true;
		m_updatedProp[(int)schemaIndex] = true;
	}

	private Guid retrieveSchemaGuid(SPWorkItemCollection.Schema schemaIndex)
	{
		return SPUtility.ObjectToGuid(retrieveSchema(schemaIndex));
	}

	private DateTime retrieveSchemaDateTime(SPWorkItemCollection.Schema schemaIndex)
	{
		return SPUtility.ObjectToDateTime(retrieveSchema(schemaIndex));
	}

	private object retrieveSchema(SPWorkItemCollection.Schema schemaIndex)
	{
		m_createdProp[(int)schemaIndex] = true;
		if (!m_bDataInitialized)
		{
			FetchData();
		}
		if (m_arrData == null)
		{
			throw new ArgumentNullException();
		}
		return m_arrData[(uint)schemaIndex, m_index];
	}

	public void Update()
	{
		m_workItemIdToFetch = Id;
		try
		{
			DateTime deliveryDate = DateTime.MinValue;
			byte[] binaryPayload = null;
			string textPayload = null;
			if (m_updatedProp[0])
			{
				deliveryDate = DeliveryDate;
			}
			if (m_updatedProp[12])
			{
				binaryPayload = m_binaryPayload;
			}
			if (m_updatedProp[13])
			{
				textPayload = m_textPayload;
			}
			m_workItems.UpdateWorkItem(Id, deliveryDate, binaryPayload, textPayload);
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(913596780u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "{0}", ex.Message);
		}
		finally
		{
			m_bDataInitialized = false;
		}
	}

	internal void Delete()
	{
		m_workItemIdToFetch = Id;
		try
		{
			if (!m_bDeleted)
			{
				m_workItems.DeleteWorkItem(SiteId, Id);
				m_bDeleted = true;
			}
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(913596781u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "{0}", ex.Message);
		}
		finally
		{
			m_bDataInitialized = false;
		}
	}

	private void FetchData()
	{
		try
		{
			uint columnCount = 0u;
			uint rowCount = 0u;
			object variantWorkItems = null;
			m_workItems.GetWorkItem(m_workItemIdToFetch, out columnCount, out rowCount, out variantWorkItems);
			if (variantWorkItems == null)
			{
				throw new ArgumentNullException();
			}
			m_arrData = (object[,])variantWorkItems;
			m_index = 0u;
		}
		catch (Exception ex)
		{
			ULS.SendTraceTag(913596785u, ULSCat.msoulscat_WSS_General, ULSTraceLevel.Medium, "{0}", ex.Message);
		}
		finally
		{
			m_bDataInitialized = true;
			for (int i = 0; i < 15; i++)
			{
				m_createdProp[i] = false;
				m_updatedProp[i] = false;
			}
		}
	}
}
