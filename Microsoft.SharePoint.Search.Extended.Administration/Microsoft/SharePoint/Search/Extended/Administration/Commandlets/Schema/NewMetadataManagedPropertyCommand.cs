using System.Management.Automation;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

[Cmdlet("New", "FASTSearchMetadataManagedProperty")]
internal sealed class NewMetadataManagedPropertyCommand : SchemaCommandBase
{
	[Parameter(Mandatory = true)]
	[ValidateNotNullOrEmpty]
	public string Name { get; set; }

	[Parameter(Mandatory = false)]
	public string Description { get; set; }

	[Parameter(Mandatory = true, HelpMessage = "1=Text, 2=Integer, 3=Boolean, 4=Float, 5=Decimal, 6=Datetime")]
	[ValidateNotNullOrEmpty]
	public int Type { get; set; }

	protected override void ProcessRecordInternal()
	{
		ManagedPropertyCollection allManagedProperties = base.Schema.AllManagedProperties;
		ManagedType managedType = SchemaMethods.GetManagedType(Type);
		string description = Description ?? "";
		ManagedProperty sendToPipeline = allManagedProperties.Create(Name, description, managedType);
		WriteObject(sendToPipeline);
	}
}
