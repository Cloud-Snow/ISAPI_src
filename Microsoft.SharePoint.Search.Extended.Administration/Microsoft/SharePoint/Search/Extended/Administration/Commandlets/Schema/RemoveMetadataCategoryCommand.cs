using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

[Cmdlet("Remove", "FASTSearchMetadataCategory", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.High)]
internal sealed class RemoveMetadataCategoryCommand : SchemaCommandBase
{
	private bool force;

	[Parameter(ParameterSetName = "Category", Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	public Category Category { get; set; }

	[Alias(new string[] { "CategoryName", "N" })]
	[Parameter(ParameterSetName = "Name", Mandatory = true, Position = 0, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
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
		Category category = null;
		switch (base.ParameterSetName)
		{
		case "Category":
			category = Category;
			break;
		case "Name":
			category = base.Schema.AllCategories[Name];
			break;
		}
		if (category == null)
		{
			throw new AdminException(ErrorCodeRes.CategoryDoesNotExistsError, Name);
		}
		if ((bool)Force || ShouldProcess($"{category.Name}"))
		{
			WriteVerbose($"Removing Category {category.Name}");
			category.Delete();
		}
	}
}
