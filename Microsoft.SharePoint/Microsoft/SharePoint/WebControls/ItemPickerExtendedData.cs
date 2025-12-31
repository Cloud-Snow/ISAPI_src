using System;
using System.Security.Permissions;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

/// <summary>Represents extended data for an ItemPicker user control.</summary>
[Serializable]
[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class ItemPickerExtendedData
{
	private string primaryColumnName;

	private bool usesFileBackedMetadataCatalog;

	private string entityName;

	private string entityNamespace;

	private string systemInstanceName;

	private bool fillDefaultSecondaryColumns;

	private string[] secondaryColumnNames;

	/// <summary>Returns or sets the name of the primary column for the selected entity instance.</summary>
	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public string PrimaryColumnName
	{
		get
		{
			return primaryColumnName;
		}
		set
		{
			primaryColumnName = value;
		}
	}

	public bool UsesFileBackedMetadataCatalog
	{
		get
		{
			return usesFileBackedMetadataCatalog;
		}
		set
		{
			usesFileBackedMetadataCatalog = value;
		}
	}

	/// <summary>Returns or sets the name of the parent entity for the selected entity instance.</summary>
	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public string EntityName
	{
		get
		{
			return entityName;
		}
		set
		{
			entityName = value;
		}
	}

	/// <summary>Returns or sets the namespace of the parent entity of the selected instance.</summary>
	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public string EntityNamespace
	{
		get
		{
			return entityNamespace;
		}
		set
		{
			entityNamespace = value;
		}
	}

	/// <summary>Returns or sets the name of the system instance.</summary>
	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public string SystemInstanceName
	{
		get
		{
			return systemInstanceName;
		}
		set
		{
			systemInstanceName = value;
		}
	}

	public bool FillDefaultSecondaryColumns
	{
		get
		{
			return fillDefaultSecondaryColumns;
		}
		set
		{
			fillDefaultSecondaryColumns = value;
		}
	}

	/// <summary>Returns a String that contains the names of additional column names.</summary>
	/// <returns>Returns <see cref="T:System.String" />.</returns>
	public string[] GetSecondaryColumnNames()
	{
		if (secondaryColumnNames == null && fillDefaultSecondaryColumns)
		{
			IMetadataCatalog metadataCatalog = (usesFileBackedMetadataCatalog ? BdcClientUtil.GetFileBackedMetadataCatalog(SPContext.Current.Web) : BdcClientUtil.MetadataCatalog);
			IEntity entity = metadataCatalog.GetEntity(entityNamespace, entityName);
			IFieldCollection fields = entity.GetDefaultSpecificFinderView().Fields;
			secondaryColumnNames = new string[fields.Count];
			for (int i = 0; i < fields.Count; i++)
			{
				secondaryColumnNames[i] = fields[i].Name;
			}
		}
		return secondaryColumnNames;
	}

	/// <summary>Sets the secondary column names from which to pull data about the entity instance.</summary>
	/// <param name="columnNames">Specifies a comma-delimited list of column names.</param>
	public void SetSecondaryColumnNames(string[] columnNames)
	{
		secondaryColumnNames = columnNames;
	}

	/// <summary>Initializes an new instance of the <see cref="T:Microsoft.SharePoint.WebControls.ItemPickerExtendedData" /> user control.</summary>
	public ItemPickerExtendedData()
	{
	}
}
