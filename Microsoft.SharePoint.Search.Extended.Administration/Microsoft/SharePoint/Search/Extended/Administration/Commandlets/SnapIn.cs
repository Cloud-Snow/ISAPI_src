using System.Collections.ObjectModel;
using System.ComponentModel;
using System.Management.Automation;
using System.Management.Automation.Runspaces;
using Microsoft.SharePoint.Search.Extended.Administration.Commandlets.Schema;

namespace Microsoft.SharePoint.Search.Extended.Administration.Commandlets;

[RunInstaller(true)]
internal sealed class SnapIn : CustomPSSnapIn
{
	private const string HELP_FILE = "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml";

	private Collection<CmdletConfigurationEntry> cmdlets = new Collection<CmdletConfigurationEntry>();

	private Collection<ProviderConfigurationEntry> providers = new Collection<ProviderConfigurationEntry>();

	private Collection<TypeConfigurationEntry> types = new Collection<TypeConfigurationEntry>();

	private Collection<FormatConfigurationEntry> format = new Collection<FormatConfigurationEntry>();

	public override string Name => "Administration.Powershell";

	public override string Vendor => "Microsoft";

	public override string Description => "FASTSearch administration operations";

	public override Collection<CmdletConfigurationEntry> Cmdlets => cmdlets;

	public override Collection<ProviderConfigurationEntry> Providers => providers;

	public override Collection<TypeConfigurationEntry> Types => types;

	public override Collection<FormatConfigurationEntry> Formats => format;

	public SnapIn()
	{
		cmdlets.Add(new CmdletConfigurationEntry("Remove-FASTSearchSearchSettingGroup", typeof(RemoveSearchSettingGroupCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Get-FASTSearchSearchSettingGroup", typeof(GetSearchSettingGroupCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("New-FASTSearchSearchSettingGroup", typeof(AddSearchSettingGroupCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("New-FASTSearchContentCollection", typeof(NewCollectionCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Remove-FASTSearchContentCollection", typeof(RemoveCollectionCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Clear-FASTSearchContentCollection", typeof(ClearCollectionCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Get-FASTSearchContentCollection", typeof(GetCollectionCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Get-FASTSearchDocumentProcessingPipeline", typeof(GetDocumentProcessingPipelineCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Add-FASTSearchResource", typeof(AddResourceCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Get-FASTSearchResource", typeof(GetResourceCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Remove-FASTSearchResource", typeof(RemoveResourceCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("New-FASTSearchMetadataManagedProperty", typeof(NewMetadataManagedPropertyCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("New-FASTSearchMetadataRankProfile", typeof(NewMetadataRankProfileCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("New-FASTSearchMetadataCategory", typeof(NewMetadataCategoryCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("New-FASTSearchMetadataFullTextIndex", typeof(NewMetadataFullTextIndexCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("New-FASTSearchMetadataCrawledProperty", typeof(NewMetadataCrawledPropertyCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("New-FASTSearchMetadataFullTextIndexMapping", typeof(NewMetadataFullTextIndexMappingCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("New-FASTSearchMetadataCrawledPropertyMapping", typeof(NewMetadataCrawledPropertyMappingCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Get-FASTSearchMetadataManagedProperty", typeof(GetMetadataManagedPropertyCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Get-FASTSearchMetadataCrawledProperty", typeof(GetMetadataCrawledPropertyCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Get-FASTSearchMetadataRankProfile", typeof(GetMetadataRankProfileCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Get-FASTSearchMetadataFullTextIndex", typeof(GetMetadataFullTextIndexCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Get-FASTSearchMetadataCategory", typeof(GetMetadataCategoryCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Get-FASTSearchMetadataFullTextIndexMapping", typeof(GetMetadataFullTextIndexMappingCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Get-FASTSearchMetadataCrawledPropertyMapping", typeof(GetMetadataCrawledPropertyMappingCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Set-FASTSearchMetadataManagedProperty", typeof(SetMetadataManagedPropertyCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Set-FASTSearchMetadataCrawledProperty", typeof(SetMetadataCrawledPropertyCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Set-FASTSearchMetadataRankProfile", typeof(SetMetadataRankProfileCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Set-FASTSearchMetadataFullTextIndex", typeof(SetMetadataFullTextIndexCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Set-FASTSearchMetadataCategory", typeof(SetMetadataCategoryCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Set-FASTSearchMetadataFullTextIndexMapping", typeof(SetMetadataFullTextIndexMappingCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Set-FASTSearchMetadataCrawledPropertyMapping", typeof(SetMetadataCrawledPropertyMappingCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Remove-FASTSearchMetadataManagedProperty", typeof(RemoveMetadataManagedPropertyCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Remove-FASTSearchMetadataRankProfile", typeof(RemoveMetadataRankProfileCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Remove-FASTSearchMetadataCategory", typeof(RemoveMetadataCategoryCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Remove-FASTSearchMetadataFullTextIndex", typeof(RemoveMetadataFullTextIndexCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Remove-FASTSearchMetadataFullTextIndexMapping", typeof(RemoveMetadataFullTextIndexMappingCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Remove-FASTSearchMetadataCrawledPropertyMapping", typeof(RemoveMetadataCrawledPropertyMappingCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Install-FASTSearchAdminDatabase", typeof(InstallAdminDatabaseCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
		cmdlets.Add(new CmdletConfigurationEntry("Uninstall-FASTSearchAdminDatabase", typeof(UninstallAdminDatabaseCommand), "Microsoft.SharePoint.Search.Extended.Administration.dll-Help.xml"));
	}
}
