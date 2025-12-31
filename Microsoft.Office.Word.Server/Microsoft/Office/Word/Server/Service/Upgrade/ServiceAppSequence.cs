using System.Runtime.InteropServices;
using Microsoft.SharePoint.Upgrade;

namespace Microsoft.Office.Word.Server.Service.Upgrade;

[Guid("0B857428-AD8D-4400-91E2-615F010268C1")]
[TargetUpgradableObject(typeof(WordServiceApplication))]
internal sealed class ServiceAppSequence : SPSequence
{
	private WordServiceApplication WordServiceApplication => (WordServiceApplication)base.UpgradableObject;

	public override void AddNextLevelObjects()
	{
		base.AddNextLevelObjects();
		WordServiceApplication wordServiceApplication = WordServiceApplication;
		if (wordServiceApplication != null)
		{
			base.HierarchyManager.AddNextLevelObject(wordServiceApplication, wordServiceApplication.Database);
		}
	}
}
