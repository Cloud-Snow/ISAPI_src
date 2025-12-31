using System;
using System.Collections;
using System.Collections.Generic;
using System.Collections.Specialized;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Library;
using Microsoft.SharePoint.Meetings;
using Microsoft.SharePoint.Security;
using Microsoft.SharePoint.Utilities;

namespace Microsoft.SharePoint;

/// <summary>Represents a collection of <see cref="T:Microsoft.SharePoint.SPListItemVersion" /> objects.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPListItemVersionCollection : SPBaseCollection
{
	private SPWeb m_Web;

	private SPListItem m_Item;

	private StringCollection m_scFields;

	private SPQuery m_Query;

	private int m_cVersions;

	private int m_cColumns;

	private object[,] m_arrItemVersionsData;

	private SPFieldMap m_mapFields;

	private Hashtable m_mapIdToVersion;

	/// <summary>Gets the parent Web site of the version collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPWeb" /> object that represents the parent Web site.</returns>
	public SPWeb Web => m_Web;

	/// <summary>Gets the parent list item of the version collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItem" /> object that represents the parent list item.</returns>
	public SPListItem ListItem => m_Item;

	/// <summary>Gets the number of versions in the collection.</summary>
	/// <returns>A 32-bit integer that indicates the number of versions.</returns>
	public override int Count
	{
		[SharePointPermission(SecurityAction.Demand, ObjectModel = true)]
		get
		{
			EnsureVersionsData();
			return m_cVersions;
		}
	}

	/// <summary>Gets the version at the specified index in the collection.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItemVersion" /> object that represents the list item version.</returns>
	/// <param name="iIndex">A 32-bit integer that specifies the index of the version.</param>
	public SPListItemVersion this[int iIndex]
	{
		get
		{
			EnsureVersionsData();
			if (iIndex < 0 || iIndex >= m_cVersions)
			{
				throw new ArgumentOutOfRangeException();
			}
			return new SPListItemVersion(this, iIndex);
		}
	}

	private object this[int iColumn, int iIndex]
	{
		get
		{
			EnsureVersionsData();
			if (iIndex < 0 || iIndex >= m_cVersions)
			{
				throw new ArgumentOutOfRangeException();
			}
			if (iColumn < 0 || iColumn >= m_cColumns)
			{
				throw new ArgumentOutOfRangeException();
			}
			return m_arrItemVersionsData[iColumn, iIndex];
		}
	}

	internal override bool IsDirty => null == m_mapFields;

	internal SPListItemVersionCollection(SPWeb web, SPListItem item)
	{
		m_Web = web;
		m_Item = item;
	}

	internal override object ItemAtIndex(int iIndex)
	{
		EnsureVersionsData();
		return this[iIndex];
	}

	internal void Dirty()
	{
		m_cVersions = 0;
		m_arrItemVersionsData = null;
		m_mapFields = null;
		m_mapIdToVersion = null;
	}

	internal override void Undirty()
	{
		EnsureVersionsData();
	}

	internal SPField GetFieldObjectForColumnNumber(int iCol)
	{
		EnsureVersionsData();
		return m_mapFields.GetFieldObject(iCol);
	}

	internal object GetRawValue(string fieldname, int iIndex)
	{
		EnsureVersionsData();
		try
		{
			int columnNumber = m_mapFields.GetColumnNumber(fieldname);
			return GetRawValue(columnNumber, iIndex);
		}
		catch (ArgumentException)
		{
		}
		return null;
	}

	internal object GetRawValue(int iCol, int iIndex)
	{
		EnsureVersionsData();
		if (iIndex < 0 || iIndex >= m_cVersions)
		{
			throw new ArgumentOutOfRangeException();
		}
		if (iCol < 0 || iCol >= m_cColumns)
		{
			throw new ArgumentOutOfRangeException();
		}
		return m_arrItemVersionsData[iCol, iIndex];
	}

	private void EnsureFields()
	{
		if (m_scFields != null)
		{
			return;
		}
		m_scFields = new StringCollection();
		foreach (SPField field in m_Item.ParentList.Fields)
		{
			if (field.Type != SPFieldType.Computed && field.Type != SPFieldType.PageSeparator)
			{
				m_scFields.Add(field.InternalName);
			}
		}
	}

	private void EnsureQuery()
	{
		if (m_Query != null)
		{
			return;
		}
		EnsureFields();
		m_Query = new SPQuery();
		m_Query.List = m_Item.ParentList;
		m_Query.DatesInUtc = true;
		m_Query.ViewAttributes = "Scope=\"RecursiveAll\" ModerationType=\"Moderator\"";
		m_Query.MeetingInstanceId = -1;
		StringBuilder stringBuilder = new StringBuilder();
		StringEnumerator enumerator = m_scFields.GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				string current = enumerator.Current;
				stringBuilder.AppendFormat("<FieldRef Name=\"{0}\" />", current);
			}
		}
		finally
		{
			if (enumerator is IDisposable disposable)
			{
				disposable.Dispose();
			}
		}
		m_Query.ViewFields = stringBuilder.ToString();
		stringBuilder = new StringBuilder();
		stringBuilder.Append("<Where><Eq><FieldRef Name=\"ID\" /><Value Type=\"integer\">");
		stringBuilder.Append(m_Item["ID"].ToString());
		stringBuilder.Append("</Value></Eq></Where><OrderBy><FieldRef Name=\"_UIVersion\" Ascending=\"FALSE\"/></OrderBy>");
		m_Query.Query = stringBuilder.ToString();
	}

	private void EnsureVersionsData()
	{
		if (m_mapFields != null)
		{
			return;
		}
		if (m_Item.HasExternalDataSource)
		{
			m_cVersions = 0;
			m_cColumns = 0;
			m_arrItemVersionsData = null;
			m_mapFields = new SPFieldMap(m_Item.ParentList, string.Empty);
			return;
		}
		EnsureQuery();
		SP2DSafeArrayWriter sP2DSafeArrayWriter = new SP2DSafeArrayWriter();
		SPStringCallback sPStringCallback = new SPStringCallback();
		SPRequest request = m_Web.Request;
		request.SetVar(m_Web.Url, "IncludeVersions", "TRUE");
		request.SetVar(m_Web.Url, "ExpandUserField", "TRUE");
		if (m_Query.MeetingInstanceId != -3)
		{
			request.SetVar(m_Web.Url, "InstanceID", m_Query.MeetingInstanceId.ToString(CultureInfo.InvariantCulture));
		}
		else
		{
			request.SetVar(m_Web.Url, "InstanceID", null);
			if (SPMeeting.IsMeetingWorkspaceWeb(m_Web))
			{
				m_Web.MeetingInformation.InitInstanceInfo();
			}
		}
		bool pbMaximalView = false;
		m_Web.Request.GetListItemDataWithCallback(m_Web.Url, m_Query.List.InternalName, null, m_Query.ViewXml, m_Query.SafeArrayFlags, sP2DSafeArrayWriter, null, sPStringCallback, out pbMaximalView);
		m_cVersions = sP2DSafeArrayWriter.RowCount;
		m_cColumns = sP2DSafeArrayWriter.ColumnCount;
		m_arrItemVersionsData = sP2DSafeArrayWriter.DataArray;
		m_mapFields = new SPFieldMap(m_Item.ParentList, sPStringCallback.StringResult);
	}

	private void EnsureVersionsMap()
	{
		if (m_mapIdToVersion == null)
		{
			EnsureVersionsData();
			int columnNumber = m_mapFields.GetColumnNumber("_UIVersion");
			m_mapIdToVersion = new Hashtable();
			for (int i = 0; i < m_cVersions; i++)
			{
				int num = Convert.ToInt32(m_arrItemVersionsData[columnNumber, i], CultureInfo.InvariantCulture);
				m_mapIdToVersion[num] = i;
			}
		}
	}

	/// <summary>Returns a version from the collection based on the specified version label.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItemVersion" /> object that represents the version.</returns>
	/// <param name="versionLabel">A string that specifies the version label of the version to return. For information about the format of version labels, see <see cref="P:Microsoft.SharePoint.SPListItemVersion.VersionLabel" />.</param>
	public SPListItemVersion GetVersionFromLabel(string versionLabel)
	{
		int versionId = ParseVersion(versionLabel);
		return GetVersionFromID(versionId);
	}

	/// <summary>Returns a version from the collection based on the specified version ID.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItemVersion" /> object that represents the version.</returns>
	/// <param name="versionId">A 32-bit integer that specifies the ID of the version to return, for example, 512, 1024, or 1536. For more information, see <see cref="P:Microsoft.SharePoint.SPListItemVersion.VersionId" />.</param>
	public SPListItemVersion GetVersionFromID(int versionId)
	{
		EnsureVersionsMap();
		object obj = m_mapIdToVersion[versionId];
		if (obj == null)
		{
			return null;
		}
		int iIndex = Convert.ToInt32(obj, CultureInfo.InvariantCulture);
		return this[iIndex];
	}

	/// <summary>Deletes the collection of versions except for the current version.</summary>
	public void DeleteAll()
	{
		m_Web.Request.DeleteAllListItemVersions(m_Web.Url, m_Item.ParentList.InternalName, m_Item.ID, 3u);
		Dirty();
	}

	/// <summary>Recycles the version collection except for the current version.</summary>
	public void RecycleAll()
	{
		m_Web.Request.DeleteAllListItemVersions(m_Web.Url, m_Item.ParentList.InternalName, m_Item.ID, 4u);
		Dirty();
	}

	/// <summary>Restores the specified version as the current item version based on the specified version label.</summary>
	/// <param name="versionLabel">A string that specifies the version label of the version to return. For information about the format of version labels, see <see cref="P:Microsoft.SharePoint.SPListItemVersion.VersionLabel" />.</param>
	public void RestoreByLabel(string versionLabel)
	{
		int versionId = ParseVersion(versionLabel);
		RestoreByID(versionId);
	}

	/// <summary>Restores the specified version as the current item version based on the specified version ID.</summary>
	/// <param name="versionId">A 32-bit integer that specifies the ID of the version to return: for example, 512, 1024, or 1536. For more information, see <see cref="P:Microsoft.SharePoint.SPListItemVersion.VersionId" />.</param>
	public void RestoreByID(int versionId)
	{
		RestoreByIDInternal(versionId, bWorkflowTask: false);
	}

	internal void RestoreByIDInternal(int versionId, bool bWorkflowTask)
	{
		EnsureVersionsMap();
		object obj = m_mapIdToVersion[versionId];
		if (obj == null)
		{
			throw new ArgumentOutOfRangeException();
		}
		int iIndex = Convert.ToInt32(obj, CultureInfo.InvariantCulture);
		RestoreInternal(iIndex, bWorkflowTask);
	}

	/// <summary>Restores the specified version as the current item version based on the specified index in the collection.</summary>
	/// <param name="iIndex">A 32-bit integer that specifies the index in the collection of the version to restore.</param>
	public void Restore(int iIndex)
	{
		RestoreInternal(iIndex, bWorkflowTask: false);
	}

	internal void RestoreInternal(int iIndex, bool bWorkflowTask)
	{
		if (iIndex < 0 || iIndex >= m_cVersions)
		{
			throw new ArgumentOutOfRangeException();
		}
		List<string> list = new List<string>();
		foreach (SPField field in m_Item.ParentList.Fields)
		{
			if (!(field is SPBusinessDataField sPBusinessDataField))
			{
				continue;
			}
			list.Add(sPBusinessDataField.RelatedField);
			string property = sPBusinessDataField.GetProperty("SecondaryFieldWssNames");
			if (!string.IsNullOrEmpty(property))
			{
				string[] array = BdcClientUtil.SplitStrings(property);
				if (array != null)
				{
					list.AddRange(array);
				}
			}
		}
		foreach (SPField field2 in m_Item.ParentList.Fields)
		{
			if (field2.Id == SPBuiltInFieldId.ContentType || (!field2.ReadOnlyField && field2.Type != SPFieldType.Attachments && field2.Type != SPFieldType.Computed) || list.Contains(field2.InternalName))
			{
				string internalName = field2.InternalName;
				try
				{
					object rawValue = GetRawValue(internalName, iIndex);
					rawValue = SPListItem.ValueFromSafeArrayObject(rawValue, field2);
					m_Item[internalName] = rawValue;
				}
				catch (SPException)
				{
				}
				catch (ArgumentException)
				{
				}
			}
		}
		m_Item.ListItems.QueryInternal.DatesInUtc = true;
		if (bWorkflowTask)
		{
			SPField sPField3 = m_Item.ParentList.Fields[SPBuiltInFieldId.WorkflowVersion];
			string internalName2 = sPField3.InternalName;
			object rawValue2 = GetRawValue(internalName2, iIndex);
			rawValue2 = SPListItem.ValueFromSafeArrayObject(rawValue2, sPField3);
			m_Item[internalName2] = rawValue2;
			m_Item.SystemUpdate();
		}
		else
		{
			m_Item.Update();
		}
		Dirty();
	}

	internal static int ParseVersion(string versionLabel)
	{
		string[] array = versionLabel.Split('.');
		int num = 0;
		int num2 = 0;
		num = int.Parse(array[0], CultureInfo.InvariantCulture);
		if (array.Length > 1)
		{
			num2 = int.Parse(array[1], CultureInfo.InvariantCulture);
		}
		return num * SPListItem.MAX_MINORVERSION + num2;
	}
}
