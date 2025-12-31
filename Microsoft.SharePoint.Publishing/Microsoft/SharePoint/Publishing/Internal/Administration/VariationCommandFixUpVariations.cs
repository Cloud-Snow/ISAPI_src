using System;
using System.Collections.ObjectModel;
using System.Globalization;
using System.IO;
using System.Web;

namespace Microsoft.SharePoint.Publishing.Internal.Administration;

internal sealed class VariationCommandFixUpVariations : CommandLineOperation
{
	private const string Name = "variationsfixuptool";

	internal override string CommandName => "variationsfixuptool";

	internal override string HelpMessage
	{
		get
		{
			string text = string.Format(CultureInfo.InvariantCulture, "  -{0} <absolute web URL> \r\n", new object[1] { "url" });
			text += string.Format(CultureInfo.InvariantCulture, "  \t [-{0}] \r\n", new object[1] { "recurse" });
			text += string.Format(CultureInfo.InvariantCulture, "  \t [-{0} <label to fix or spawn>] \r\n", new object[1] { "label" });
			text += string.Format(CultureInfo.InvariantCulture, "  \t [-{0}] \r\n", new object[1] { "fix" });
			text += string.Format(CultureInfo.InvariantCulture, "  \t [-{0}] \r\n", new object[1] { "scan" });
			text += string.Format(CultureInfo.InvariantCulture, "  \t [-{0}] \r\n", new object[1] { "spawn" });
			return text + string.Format(CultureInfo.InvariantCulture, "  \t [-{0}] \r\n", new object[1] { "showrunningjobs" });
		}
	}

	internal VariationCommandFixUpVariations()
	{
		CreateParameters();
	}

	internal override void CreateParameters()
	{
		base.Parameters.Add(new CommandLineParameter("url", isRequired: true));
		base.Parameters.Add(new CommandLineParameter("label", isRequired: false));
		base.Parameters.Add(new CommandLineParameter("scan", isRequired: false));
		base.Parameters.Add(new CommandLineParameter("recurse", isRequired: false));
		base.Parameters.Add(new CommandLineParameter("fix", isRequired: false));
		base.Parameters.Add(new CommandLineParameter("spawn", isRequired: false));
		base.Parameters.Add(new CommandLineParameter("showrunningjobs", isRequired: false));
	}

	internal override int Run(out string outputString)
	{
		string text = null;
		bool recursive = false;
		string empty = string.Empty;
		try
		{
			Validate();
			text = base.Parameters["url"].Value;
			CommonUtilities.ConfirmNotNullOrEmpty(text, "url");
			if (base.Parameters["recurse"].UserTypedIn)
			{
				recursive = true;
			}
			empty = base.Parameters["label"].Value;
			FixUpTask task;
			int fixUpTask = GetFixUpTask(out task);
			if (fixUpTask > 1)
			{
				throw new CommandLineSyntaxException(Resources.GetString("CmdErrorParamValueInvalidNumberOfTasks"));
			}
			PerformTask(task, text, recursive, empty);
			outputString = string.Empty;
			return 0;
		}
		catch (CommandLineSyntaxException ex)
		{
			outputString = ex.Message;
			return -2;
		}
		catch (SPException ex2)
		{
			outputString = ex2.Message;
			return -1;
		}
	}

	private int GetFixUpTask(out FixUpTask task)
	{
		int num = 0;
		task = FixUpTask.Report;
		checked
		{
			if (base.Parameters["scan"].UserTypedIn)
			{
				num++;
			}
			if (base.Parameters["fix"].UserTypedIn)
			{
				task = FixUpTask.Fix;
				num++;
			}
			if (base.Parameters["spawn"].UserTypedIn)
			{
				task = FixUpTask.Spawn;
				num++;
			}
			if (base.Parameters["showrunningjobs"].UserTypedIn)
			{
				task = FixUpTask.CurrentSpawns;
				num++;
			}
			return num;
		}
	}

	private static void PerformTask(FixUpTask todo, string url, bool recursive, string label)
	{
		Uri result = null;
		if (Uri.TryCreate(url, UriKind.Absolute, out result))
		{
			using (SPSite sPSite = new SPSite(url))
			{
				SPWeb sPWeb = sPSite.OpenWeb(HttpUtility.UrlDecode(result.AbsolutePath));
				if (!sPWeb.Exists)
				{
					throw new SPException(string.Format(CultureInfo.InvariantCulture, Resources.GetString("CmdErrorParamValueInvalidWeb"), new object[1] { url }));
				}
				PublishingWeb publishingWeb = null;
				if (todo != FixUpTask.CurrentSpawns && string.Compare(url, sPSite.Url, StringComparison.OrdinalIgnoreCase) != 0)
				{
					if (!PublishingWeb.IsPublishingWeb(sPWeb))
					{
						throw new SPException(string.Format(CultureInfo.InvariantCulture, Resources.GetString("CmdErrorParamValueInvalidPublishingWeb"), new object[1] { url }));
					}
					publishingWeb = PublishingWeb.GetPublishingWeb(sPWeb);
				}
				CachedVariationSettings cachedVariationSettings = CachedVariationSettings.CreateVariationSettings(sPSite, forceRefresh: true);
				ReadOnlyCollection<VariationLabel> labels = cachedVariationSettings.Labels;
				if (labels == null || cachedVariationSettings.SourceLabel == null)
				{
					throw new SPException(string.Format(CultureInfo.InvariantCulture, Resources.GetString("CmdErrorNoVariations"), new object[1] { sPSite.Url }));
				}
				string siteRelativeUrlFromFullUrl = CommonUtilities.GetSiteRelativeUrlFromFullUrl(cachedVariationSettings.RootPublishingWebUrl);
				string siteRelativeUrlFromFullUrl2 = CommonUtilities.GetSiteRelativeUrlFromFullUrl(cachedVariationSettings.SourceLabel.TopWebUrl);
				if (publishingWeb == null || publishingWeb.Web.ServerRelativeUrl.Equals(siteRelativeUrlFromFullUrl, StringComparison.OrdinalIgnoreCase))
				{
					if (publishingWeb != null)
					{
						PublishingWeb.CloseFull(publishingWeb);
					}
					SPWeb web = sPSite.OpenWeb(siteRelativeUrlFromFullUrl2);
					publishingWeb = PublishingWeb.GetPublishingWeb(web);
				}
				if (!publishingWeb.IsInVariationSourceHierarchy)
				{
					throw new SPException(string.Format(CultureInfo.InvariantCulture, Resources.GetString("CmdErrorAreaNotInVariationSource"), new object[1] { publishingWeb.Url }));
				}
				try
				{
					switch (todo)
					{
					case FixUpTask.Report:
						VariationsTool.ReportOperation(sPSite, publishingWeb, recursive, label);
						break;
					case FixUpTask.Fix:
						VariationsTool.FixOperation(sPSite, publishingWeb, recursive, label);
						break;
					case FixUpTask.Spawn:
						VariationsTool.SpawnOperation(sPSite, publishingWeb, recursive, label);
						break;
					case FixUpTask.CurrentSpawns:
						VariationsTool.CurrentSpawnsOperation(sPSite);
						break;
					}
					return;
				}
				catch (InvalidDataException ex)
				{
					throw new SPException(ex.Message);
				}
				finally
				{
					publishingWeb?.Close();
					sPWeb?.Close();
				}
			}
		}
		throw new SPException(string.Format(CultureInfo.InvariantCulture, Resources.GetString("CmdErrorParamValueInvalidUrl"), new object[1] { url }));
	}
}
