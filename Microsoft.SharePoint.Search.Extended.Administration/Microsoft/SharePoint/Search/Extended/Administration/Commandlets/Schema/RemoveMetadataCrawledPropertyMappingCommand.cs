using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

[Cmdlet("Remove", "FASTSearchMetadataCrawledPropertyMapping", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.High)]
internal sealed class RemoveMetadataCrawledPropertyMappingCommand : SchemaCommandBase
{
	private bool force;

	[Parameter(Mandatory = true)]
	[ValidateNotNullOrEmpty]
	public ManagedProperty ManagedProperty { get; set; }

	[Parameter(Mandatory = true)]
	[ValidateNotNullOrEmpty]
	public CrawledProperty CrawledProperty { get; set; }

	[Parameter]
	public SwitchParameter Force
	{
		get
		{
			return force;
		}
		set
		{
			force = value;
		}
	}

	protected override void ProcessRecordInternal()
	{
		CrawledPropertyMapping crawledPropertyMappings = ManagedProperty.GetCrawledPropertyMappings();
		if ((bool)Force || ShouldProcess($"{CrawledProperty.Propset}:{CrawledProperty.Name}:{CrawledProperty.VariantType}"))
		{
			WriteVerbose($"Removing mapping between Crawled Property {CrawledProperty.Propset}:{CrawledProperty.Name}:{CrawledProperty.VariantType} and Managed Property {ManagedProperty.Name}");
			if (crawledPropertyMappings.Contains(CrawledProperty))
			{
				crawledPropertyMappings.Remove(CrawledProperty);
				ManagedProperty.SetCrawledPropertyMappings(crawledPropertyMappings);
			}
			else
			{
				WriteObject("Crawled Property {0}:{1}:{2} was not mapped to Managed Property {3}.");
			}
		}
	}
}
