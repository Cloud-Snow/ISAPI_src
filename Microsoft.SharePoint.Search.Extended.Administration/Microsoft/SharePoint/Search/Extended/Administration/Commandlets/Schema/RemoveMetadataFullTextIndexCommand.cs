using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

[Cmdlet("Remove", "FASTSearchMetadataFullTextIndex", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.High)]
internal sealed class RemoveMetadataFullTextIndexCommand : SchemaCommandBase
{
	private bool force;

	[Parameter(ParameterSetName = "FullTextIndex", Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	public FullTextIndex FullTextIndex { get; set; }

	[Parameter(ParameterSetName = "Name", Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	public string Name { get; set; }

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
		FullTextIndex fullTextIndex = null;
		switch (base.ParameterSetName)
		{
		case "FullTextIndex":
			fullTextIndex = FullTextIndex;
			break;
		case "Name":
			fullTextIndex = base.Schema.AllFullTextIndecies[Name];
			break;
		}
		if (fullTextIndex == null)
		{
			throw new AdminException(ErrorCodeRes.FullTextIndexDoesNotExistsError, Name);
		}
		if ((bool)Force || ShouldProcess($"{fullTextIndex.Name}"))
		{
			WriteVerbose($"Removing Full Text Index {fullTextIndex.Name}");
			fullTextIndex.Delete();
		}
	}
}
