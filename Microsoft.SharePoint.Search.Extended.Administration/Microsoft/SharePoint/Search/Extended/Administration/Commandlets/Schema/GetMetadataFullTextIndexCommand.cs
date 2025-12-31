using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

[Cmdlet("Get", "FASTSearchMetadataFullTextIndex")]
internal sealed class GetMetadataFullTextIndexCommand : SchemaCommandBase
{
	[Alias(new string[] { "FullTextIndexName", "N" })]
	[Parameter(ParameterSetName = "Name", Mandatory = false, Position = 0, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	[ValidateNotNullOrEmpty]
	public string Name { get; set; }

	protected override void ProcessRecordInternal()
	{
		FullTextIndexCollection allFullTextIndecies = base.Schema.AllFullTextIndecies;
		if (Name != null)
		{
			WildcardOptions options = WildcardOptions.Compiled | WildcardOptions.IgnoreCase;
			WildcardPattern wildcardPattern = new WildcardPattern(Name, options);
			{
				foreach (FullTextIndex item in allFullTextIndecies)
				{
					if (wildcardPattern.IsMatch(item.Name))
					{
						WriteObject(item);
					}
				}
				return;
			}
		}
		foreach (FullTextIndex item2 in allFullTextIndecies)
		{
			WriteObject(item2);
		}
	}
}
