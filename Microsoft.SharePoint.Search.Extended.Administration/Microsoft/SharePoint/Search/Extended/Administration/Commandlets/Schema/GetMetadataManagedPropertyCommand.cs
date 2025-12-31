using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

[Cmdlet("Get", "FASTSearchMetadataManagedProperty")]
internal sealed class GetMetadataManagedPropertyCommand : SchemaCommandBase
{
	[Alias(new string[] { "ManagedPropertyName", "N" })]
	[Parameter(ParameterSetName = "Name", Mandatory = false, Position = 0, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	[ValidateNotNullOrEmpty]
	public string Name { get; set; }

	protected override void ProcessRecordInternal()
	{
		ManagedPropertyCollection allManagedProperties = base.Schema.AllManagedProperties;
		if (Name != null)
		{
			WildcardOptions options = WildcardOptions.Compiled | WildcardOptions.IgnoreCase;
			WildcardPattern wildcardPattern = new WildcardPattern(Name, options);
			{
				foreach (ManagedProperty item in allManagedProperties)
				{
					if (wildcardPattern.IsMatch(item.Name))
					{
						WriteObject(item);
					}
				}
				return;
			}
		}
		foreach (ManagedProperty item2 in allManagedProperties)
		{
			WriteObject(item2);
		}
	}
}
