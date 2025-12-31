using Microsoft.SharePoint.Administration;

namespace Microsoft.SharePoint.Upgrade;

[TargetSchemaVersion("16.0.3.0")]
internal class UpdateVisioMetroFileParserRegistration : SPWebServiceAction
{
	public override string Description => "Add SPDocumentParser.OfficeParser for Visio New file formats.";

	public override void Upgrade()
	{
		string[] array = new string[6] { "vsdx", "vsdm", "vstx", "vstm", "vssx", "vssm" };
		SPWebService webService = base.WebService;
		base.Log.InfoTag(17056609u, "Registering Visio New file format extensions for WebService: " + webService.Name + " ...\n");
		string[] array2 = array;
		foreach (string text in array2)
		{
			if (!webService.PluggableParsers.ContainsKey(text))
			{
				SPDocumentParser value = new SPDocumentParser("SharePoint.SPDocumentParser.OfficeParser", text);
				webService.PluggableParsers.Add(text, value);
			}
		}
		base.Log.InfoTag(17056610u, "\tCommitting new info to DB...\n");
		webService.Update();
	}
}
