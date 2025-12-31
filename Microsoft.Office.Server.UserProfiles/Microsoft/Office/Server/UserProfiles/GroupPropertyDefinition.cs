using System;

namespace Microsoft.Office.Server.UserProfiles;

internal class GroupPropertyDefinition
{
	internal long propertyId;

	internal string propertyName;

	internal string uri;

	internal int dataTypeId;

	internal string dataType;

	internal Guid? termSetId;

	internal int length;

	internal byte blobType;

	internal bool isSection;

	internal bool isMultiValued;

	internal bool isAlias;

	internal bool isAuxiliary;

	internal bool isUpgrade;

	internal bool isUpgradePrivate;

	internal bool isSearchable;

	internal byte separator;

	internal bool isExpand;

	internal bool isEventLog;

	internal bool isSystem;

	internal bool isVisible;

	internal bool isVisibleOnViewer;

	internal bool isReplicable;

	internal int displayOrder;

	internal bool isEditable;

	internal bool isAdminEditOnly;

	internal bool isImport;

	internal bool donotUseTaxonomy;

	internal GroupPropertyDefinition(long propertyId, string propertyName, string uri, int dataTypeId, string dataType, Guid? termSetId, int length, byte blobType, bool isSection, bool isMultiValued, bool isAlias, bool isAuxiliary, bool isUpgrade, bool isUpgradePrivate, bool isSearchable, byte separator, bool isExpand, bool isEventLog, bool isSystem, bool isVisible, bool isVisibleOnViewer, bool isReplicable, int displayOrder, bool isEditable, bool isAdminEditOnly, bool isImport, bool donotUseTaxonomy)
	{
		this.propertyId = propertyId;
		this.propertyName = propertyName;
		this.uri = uri;
		this.dataTypeId = dataTypeId;
		this.dataType = dataType;
		this.termSetId = termSetId;
		this.length = length;
		this.blobType = blobType;
		this.isSection = isSection;
		this.isMultiValued = isMultiValued;
		this.isAlias = isAlias;
		this.isAuxiliary = isAuxiliary;
		this.isUpgrade = isUpgrade;
		this.isUpgradePrivate = isUpgradePrivate;
		this.isSearchable = isSearchable;
		this.separator = separator;
		this.isExpand = isExpand;
		this.isEventLog = isEventLog;
		this.isSystem = isSystem;
		this.isVisible = isVisible;
		this.isVisibleOnViewer = isVisibleOnViewer;
		this.isReplicable = isReplicable;
		this.displayOrder = displayOrder;
		this.isEditable = isEditable;
		this.isAdminEditOnly = isAdminEditOnly;
		this.isImport = isImport;
		this.donotUseTaxonomy = donotUseTaxonomy;
	}
}
