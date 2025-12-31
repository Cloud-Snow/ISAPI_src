using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

[Cmdlet("Get", "FASTSearchMetadataFullTextIndexMapping")]
internal sealed class GetMetadataFullTextIndexMappingCommand : SchemaCommandBase
{
	[Parameter(Mandatory = false, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	[ValidateNotNullOrEmpty]
	public ManagedProperty ManagedProperty { get; set; }

	[Parameter(Mandatory = false, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	[ValidateNotNullOrEmpty]
	public FullTextIndex FullTextIndex { get; set; }

	protected override void ProcessRecordInternal()
	{
		ManagedPropertyCollection allManagedProperties = base.Schema.AllManagedProperties;
		if (ManagedProperty != null && FullTextIndex != null)
		{
			WriteDebug("Try to get exact Full Text Index Mapping");
			FullTextIndexMappingCollection fullTextIndexMappings = ManagedProperty.GetFullTextIndexMappings();
			{
				foreach (FullTextIndexMapping item in fullTextIndexMappings)
				{
					if (item.FullTextIndex.Name.Equals(FullTextIndex.Name))
					{
						WriteObject(item);
					}
				}
				return;
			}
		}
		if (ManagedProperty != null)
		{
			WriteDebug("Try to get all FullTextIndexMappings for given Managed Property");
			FullTextIndexMappingCollection fullTextIndexMappings = ManagedProperty.GetFullTextIndexMappings();
			{
				foreach (FullTextIndexMapping item2 in fullTextIndexMappings)
				{
					WriteObject(item2);
				}
				return;
			}
		}
		if (FullTextIndex != null)
		{
			WriteDebug("Try to get all FullTextIndexMappings for given Full Text Index");
			{
				foreach (ManagedProperty item3 in allManagedProperties)
				{
					FullTextIndexMappingCollection fullTextIndexMappings = item3.GetFullTextIndexMappings();
					foreach (FullTextIndexMapping item4 in fullTextIndexMappings)
					{
						if (item4.FullTextIndex.Name == FullTextIndex.Name)
						{
							WriteObject(item4);
						}
					}
				}
				return;
			}
		}
		WriteDebug("Try to get all FullTextIndexMappings");
		foreach (ManagedProperty item5 in allManagedProperties)
		{
			FullTextIndexMappingCollection fullTextIndexMappings = item5.GetFullTextIndexMappings();
			foreach (FullTextIndexMapping item6 in fullTextIndexMappings)
			{
				WriteObject(item6);
			}
		}
	}
}
