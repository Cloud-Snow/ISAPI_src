using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

[Cmdlet("Set", "FASTSearchMetadataManagedProperty")]
internal sealed class SetMetadataManagedPropertyCommand : SchemaCommandBase
{
	[Parameter(Mandatory = false)]
	public bool? MergeCrawledProperties;

	[Parameter(Mandatory = false)]
	public bool? Queryable;

	[Parameter(Mandatory = false)]
	public bool? RefinementEnabled;

	[Parameter(Mandatory = false)]
	public int? SortableType;

	[Parameter(Mandatory = false)]
	public int? SummaryType;

	[Parameter(Mandatory = false)]
	public bool? StemmingEnabled;

	[Parameter(Mandatory = false)]
	public int? DecimalPlaces;

	[Parameter(Mandatory = false)]
	public int? MaxIndexSize;

	[Parameter(Mandatory = false)]
	public int? MaxResultSize;

	[Parameter(Mandatory = false)]
	public bool? IsMapped;

	[Parameter(ParameterSetName = "ManagedProperty", Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	public ManagedProperty ManagedProperty { get; set; }

	[Alias(new string[] { "ManagedPropertyName", "N" })]
	[Parameter(ParameterSetName = "Name", Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	public string Name { get; set; }

	[Parameter(Mandatory = false)]
	public string Description { get; set; }

	protected override void ProcessRecordInternal()
	{
		ManagedProperty managedProperty = base.ParameterSetName switch
		{
			"ManagedProperty" => ManagedProperty, 
			"Name" => base.Schema.AllManagedProperties[Name], 
			_ => throw new AdminException(ErrorCodeRes.InvalidParameterSet), 
		};
		if (Description != null)
		{
			managedProperty.Description = Description;
		}
		if (MergeCrawledProperties.HasValue)
		{
			managedProperty.MergeCrawledProperties = MergeCrawledProperties.Value;
		}
		if (Queryable.HasValue)
		{
			managedProperty.Queryable = Queryable.Value;
		}
		if (RefinementEnabled.HasValue)
		{
			managedProperty.RefinementEnabled = RefinementEnabled.Value;
		}
		if (SortableType.HasValue)
		{
			ManagedPropertySortableType managedPropertySortableType = SchemaMethods.GetManagedPropertySortableType(SortableType.Value);
			managedProperty.SortableType = managedPropertySortableType;
		}
		if (SummaryType.HasValue)
		{
			SummaryType managedPropertySummaryType = SchemaMethods.GetManagedPropertySummaryType(SummaryType.Value);
			managedProperty.SummaryType = managedPropertySummaryType;
		}
		if (MaxResultSize.HasValue)
		{
			managedProperty.MaxResultSize = MaxResultSize.Value;
		}
		if (MaxIndexSize.HasValue)
		{
			managedProperty.MaxIndexSize = MaxIndexSize.Value;
		}
		if (DecimalPlaces.HasValue)
		{
			managedProperty.DecimalPlaces = DecimalPlaces.Value;
		}
		if (IsMapped.HasValue)
		{
			managedProperty.IsMapped = IsMapped.Value;
		}
		managedProperty.Update();
		WriteObject(managedProperty);
	}
}
