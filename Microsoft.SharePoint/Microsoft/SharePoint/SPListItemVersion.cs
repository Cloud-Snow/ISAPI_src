using System;
using System.Globalization;
using System.Security.Permissions;
using System.Text;
using Microsoft.SharePoint.Client;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint;

/// <summary>Represents a version of a list item.</summary>
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
[SubsetCallableType]
public sealed class SPListItemVersion
{
	private SPListItemVersionCollection m_ItemVersions;

	private int m_iIndex;

	private SPWeb m_Web;

	/// <summary>Gets the current list item.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPListItem" /> object that represents the current list item.</returns>
	public SPListItem ListItem => m_ItemVersions.ListItem;

	/// <summary>Gets the ID of the version.</summary>
	/// <returns>A 32-bit integer that indicates the version ID. </returns>
	public int VersionId => (int)this["_UIVersion"];

	/// <summary>Gets the version number of the item version.</summary>
	/// <returns>A string that contains the major and minor version numbers separated by a period (.) in the format Major_Number.Minor_Number. </returns>
	public string VersionLabel
	{
		get
		{
			int versionId = VersionId;
			return (versionId / SPListItem.MAX_MINORVERSION).ToString(CultureInfo.InvariantCulture) + '.' + (versionId % SPListItem.MAX_MINORVERSION).ToString(CultureInfo.InvariantCulture);
		}
	}

	/// <summary>Gets the creation date and time for the item version.</summary>
	/// <returns>A System.DateTime structure that provides the date and time that the item version was created.</returns>
	public DateTime Created => (DateTime)GetValue("Modified");

	/// <summary>Gets the user that created the item version.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPUser" /> object that represents the user that created the version.</returns>
	public SPFieldUserValue CreatedBy
	{
		get
		{
			string fieldValue = (string)GetValue("Editor");
			return new SPFieldUserValue(m_Web, fieldValue);
		}
	}

	/// <summary>Gets the URL of the item version relative to the Web site that contains the item.</summary>
	/// <returns>A string that contains the Web site-relative URL of the item version. For the current item version, the string contains a value such as "Lists/MyList/1_.000". Otherwise, the string contains a value that includes the virtual directory and version ID used for versioning, such as "_vti_history/512/Lists/MyList/1_.000" or "_vti_history/1024/Lists/MyList/1_.000".</returns>
	public string Url
	{
		get
		{
			if (IsCurrentVersion)
			{
				return ListItem.Url;
			}
			StringBuilder stringBuilder = new StringBuilder("_vti_history/");
			stringBuilder.Append(VersionId);
			stringBuilder.Append('/');
			stringBuilder.Append(ListItem.Url);
			return stringBuilder.ToString();
		}
	}

	/// <summary>Gets the value that is contained by the item version at the specified index in the collection of fields that is associated with the item.</summary>
	/// <returns>An object that represents the value of the field.</returns>
	/// <param name="index">A 32-bit integer that specifies the index of the field with respect to the collection of fields in the list.</param>
	public object this[int index] => GetValue(m_ItemVersions.GetFieldObjectForColumnNumber(index), index, bRaw: false);

	/// <summary>Gets a value in the item version based on the specified column display name.</summary>
	/// <returns>An object that represents the value of the field.</returns>
	/// <param name="fieldName">A string that specifies the display name of the field.</param>
	public object this[string fieldName] => GetValue(fieldName);

	/// <summary>Gets the collection of fields that are used in the list that contains the item version.</summary>
	/// <returns>An <see cref="T:Microsoft.SharePoint.SPFieldCollection" /> object that represents the list fields.</returns>
	public SPFieldCollection Fields => ListItem.ParentList.Fields;

	public bool IsCurrentVersion => (bool)this["_IsCurrentVersion"];

	/// <summary>Gets the level of publication for the item version.</summary>
	/// <returns>A <see cref="T:Microsoft.SharePoint.SPFileLevel" /> object that represents the level of publication.</returns>
	public SPFileLevel Level
	{
		get
		{
			int num = (int)this["_Level"];
			return (SPFileLevel)num;
		}
	}

	public SPFileVersion FileVersion
	{
		get
		{
			if (ListItem != null && ListItem.File != null)
			{
				return ListItem.File.Versions.GetVersionFromID(VersionId);
			}
			return null;
		}
	}

	internal SPListItemVersion(SPListItemVersionCollection itemversions, int iIndex)
	{
		m_ItemVersions = itemversions;
		m_iIndex = iIndex;
		m_Web = m_ItemVersions.Web;
	}

	internal object GetValue(string strName)
	{
		SPField field = Fields.GetField(strName);
		return GetValue(field, -1, bRaw: false);
	}

	private object GetValue(SPField fld, int columnNumber, bool bRaw)
	{
		string internalName = fld.InternalName;
		if (SPFieldType.Computed == fld.Type && fld.FieldReferences == null)
		{
			return string.Empty;
		}
		object obj = null;
		obj = ((columnNumber < 0) ? m_ItemVersions.GetRawValue(internalName, m_iIndex) : m_ItemVersions.GetRawValue(columnNumber, m_iIndex));
		if (obj == DBNull.Value)
		{
			return null;
		}
		if (bRaw)
		{
			return obj;
		}
		return SPListItem.ValueFromSafeArrayObject(obj, fld);
	}

	/// <summary>Deletes the list item version.</summary>
	public void Delete()
	{
		DeleteCore(DeleteOp.Delete);
	}

	/// <summary>Recycles the list item version.</summary>
	public void Recycle()
	{
		DeleteCore(DeleteOp.Recycle);
	}

	private void DeleteCore(DeleteOp deleteOp)
	{
		if (IsCurrentVersion)
		{
			throw new SPException(SPResource.GetString("CannotDeleteCurrentVersion"));
		}
		m_Web.Request.DeleteListItemVersion(m_Web.Url, ListItem.ParentList.InternalName, ListItem.ID, VersionId, (uint)deleteOp);
		m_ItemVersions.Dirty();
	}
}
