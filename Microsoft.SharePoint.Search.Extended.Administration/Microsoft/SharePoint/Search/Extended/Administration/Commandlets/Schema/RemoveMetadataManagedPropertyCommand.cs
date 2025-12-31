using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Common;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

[Cmdlet("Remove", "FASTSearchMetadataManagedProperty", SupportsShouldProcess = true, ConfirmImpact = ConfirmImpact.High)]
internal sealed class RemoveMetadataManagedPropertyCommand : SchemaCommandBase
{
	private bool force;

	[Parameter(ParameterSetName = "ManagedProperty", Mandatory = true, ValueFromPipeline = true, ValueFromPipelineByPropertyName = true)]
	public ManagedProperty ManagedProperty { get; set; }

	[Alias(new string[] { "ManagedPropertyName", "N" })]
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
		ManagedProperty managedProperty = null;
		switch (base.ParameterSetName)
		{
		case "ManagedProperty":
			managedProperty = ManagedProperty;
			break;
		case "Name":
			managedProperty = base.Schema.AllManagedProperties[Name];
			break;
		}
		if (managedProperty == null)
		{
			throw new AdminException(ErrorCodeRes.ManagedPropertyDoesNotExistError, Name);
		}
		if ((bool)Force || ShouldProcess($"{managedProperty.Name}"))
		{
			WriteVerbose($"Removing Managed Property {managedProperty.Name}");
			managedProperty.Delete();
		}
	}
}
