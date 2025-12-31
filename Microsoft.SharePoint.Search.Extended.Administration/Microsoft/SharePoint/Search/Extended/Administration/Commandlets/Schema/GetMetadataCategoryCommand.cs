using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

[Cmdlet("Get", "FASTSearchMetadataCategory")]
internal sealed class GetMetadataCategoryCommand : SchemaCommandBase
{
	[Alias(new string[] { "CategoryName", "N" })]
	[Parameter(ParameterSetName = "CategoryName", Mandatory = false, Position = 0, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	[ValidateNotNullOrEmpty]
	public string Name { get; set; }

	protected override void ProcessRecordInternal()
	{
		CategoryCollection allCategories = base.Schema.AllCategories;
		if (Name != null)
		{
			WildcardOptions options = WildcardOptions.Compiled | WildcardOptions.IgnoreCase;
			WildcardPattern wildcardPattern = new WildcardPattern(Name, options);
			{
				foreach (Category item in allCategories)
				{
					if (wildcardPattern.IsMatch(item.Name))
					{
						WriteObject(item);
					}
				}
				return;
			}
		}
		foreach (Category item2 in allCategories)
		{
			WriteObject(item2);
		}
	}
}
