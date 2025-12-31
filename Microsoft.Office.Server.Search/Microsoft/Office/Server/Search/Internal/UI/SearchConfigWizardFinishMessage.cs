using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using System.Text;
using System.Web.UI;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.SharePoint.Portal.WebControls;

namespace Microsoft.Office.Server.Search.Internal.UI;

internal class SearchConfigWizardFinishMessage
{
	internal const string IMAGE_SPAN_BEGIN_TAG = "<Span style='border-width:0px; text-align: left; vertical-align:middle; width: 16px; height: 16px'>";

	internal const string TIME_SPAN_BEGIN_TAG = "<Span style='text-align: right; vertical-align:bottom; width: 40px; height: 16px'>";

	internal const string PLACEHOLDER_SPAN_BEGIN_TAG = "<Span style='text-align: left; vertical-align:bottom; width: 10px; height: 16px'>&nbsp;";

	internal const string TEXT_SPAN_BEGIN_TAG = "<Span style='text-align: left; vertical-align:bottom; height: 16px'>";

	internal const string SPAN_END_TAG = "</Span>";

	private List<Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId> actionList;

	private Microsoft.Office.Server.Search.Administration.SearchConfigWizard searchConfigWizard;

	private Microsoft.Office.Server.Search.Administration.SearchConfigWizard SearchConfigWizardOM => searchConfigWizard;

	internal SearchConfigWizardFinishMessage(Microsoft.Office.Server.Search.Administration.SearchConfigWizard scw)
	{
		if (scw == null)
		{
			ULS.SendTraceTag(1684892471u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "New SearchConfigWizardFinishMessage failed due to a null parameter 'scw'.");
			throw new ArgumentOutOfRangeException("scw");
		}
		searchConfigWizard = scw;
		actionList = searchConfigWizard.GetSearchConfigurationActionList();
	}

	private string GetDescription(Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId stageId, Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageStatusType stageStatusType)
	{
		string result = null;
		switch (stageStatusType)
		{
		default:
			throw new ArgumentOutOfRangeException("stageStatusType", stageStatusType, string.Empty);
		case Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageStatusType.YetToConfigure:
		case Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageStatusType.InProgress:
		case Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageStatusType.Complete:
		case Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageStatusType.Failure:
			switch (stageId)
			{
			case Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId.SearchService:
				switch (stageStatusType)
				{
				case Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageStatusType.Complete:
					result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_SearchService_Complete_Text);
					break;
				case Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageStatusType.Failure:
					result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_SearchService_Failure_Text);
					break;
				case Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageStatusType.InProgress:
					result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_SearchService_InProgress_Text);
					break;
				case Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageStatusType.YetToConfigure:
					result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_SearchService_YetToConfigure_Text);
					break;
				}
				break;
			case Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId.SearchServiceApplication:
				switch (stageStatusType)
				{
				case Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageStatusType.Complete:
					result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_SearchServiceApplication_Complete_Text);
					break;
				case Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageStatusType.Failure:
					result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_SearchServiceApplication_Failure_Text);
					break;
				case Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageStatusType.InProgress:
					result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_SearchServiceApplication_InProgress_Text);
					break;
				case Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageStatusType.YetToConfigure:
					result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_SearchServiceApplication_YetToConfigure_Text);
					break;
				}
				break;
			case Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId.UpdateProperty:
				switch (stageStatusType)
				{
				case Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageStatusType.Complete:
					result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_UpdateProperty_Complete_Text);
					break;
				case Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageStatusType.Failure:
					result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_UpdateProperty_Failure_Text);
					break;
				case Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageStatusType.InProgress:
					result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_UpdateProperty_InProgress_Text);
					break;
				case Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageStatusType.YetToConfigure:
					result = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_UpdateProperty_YetToConfigure_Text);
					break;
				}
				break;
			default:
				throw new NotSupportedException();
			}
			return result;
		}
	}

	private static string GetProgressFailureStartingDescription()
	{
		return Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_Failure_Starting_Description);
	}

	private static string GetProgressSuccessStartingDescription()
	{
		return Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchConfigWizard_Success_Starting_Description);
	}

	internal static string GetProgressSpanText()
	{
		return "<span id=\"lroProgressText\"></span>";
	}

	internal string GetProgressText(Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId stageInProgress, DateTime startTime)
	{
		string value = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.multipages_direction_left_align_value);
		TimeSpan runningTime = DateTime.Now - startTime;
		StringBuilder stringBuilder = new StringBuilder();
		StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		HtmlTextWriter htmlTextWriter = new HtmlTextWriter(stringWriter);
		htmlTextWriter.RenderBeginTag(HtmlTextWriterTag.Ol);
		foreach (Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId action in actionList)
		{
			htmlTextWriter.AddAttribute(HtmlTextWriterAttribute.Align, value);
			htmlTextWriter.RenderBeginTag(HtmlTextWriterTag.Div);
			htmlTextWriter.RenderBeginTag(HtmlTextWriterTag.Li);
			htmlTextWriter.Write("<Span style='text-align: left; vertical-align:bottom; width: 10px; height: 16px'>&nbsp;");
			htmlTextWriter.Write("</Span>");
			if (action < stageInProgress)
			{
				string value2 = "<img src='" + ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "kpinormal-0.GIF") + "' style='border-width:0px;' width='16px' height='16px' />";
				htmlTextWriter.Write("<Span style='border-width:0px; text-align: left; vertical-align:middle; width: 16px; height: 16px'>");
				htmlTextWriter.Write(value2);
				htmlTextWriter.Write("</Span>");
				htmlTextWriter.Write("<Span style='text-align: left; vertical-align:bottom; width: 10px; height: 16px'>&nbsp;");
				htmlTextWriter.Write("</Span>");
				htmlTextWriter.Write("<Span style='text-align: right; vertical-align:bottom; width: 40px; height: 16px'>");
				if (SearchConfigWizardOM.ContainsProvisionTime(action))
				{
					htmlTextWriter.Write(FormatRunningTime(SearchConfigWizardOM.GetProvisionTime(action)));
				}
				htmlTextWriter.Write("</Span>");
				htmlTextWriter.Write("<Span style='text-align: left; vertical-align:bottom; width: 10px; height: 16px'>&nbsp;");
				htmlTextWriter.Write("</Span>");
				htmlTextWriter.Write("<Span style='text-align: left; vertical-align:bottom; height: 16px'>");
				htmlTextWriter.Write(GetDescription(action, Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageStatusType.Complete));
				htmlTextWriter.Write("</Span>");
			}
			else if (action == stageInProgress)
			{
				string value3 = "<img src='" + ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "kpiprogressbar.GIF") + "' alt='" + Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.KpiListWebPart_LongRunningOp_IconAlt_Text) + "' style='border-width:0px;' width='63px' height='12px' />";
				StringBuilder stringBuilder2 = new StringBuilder();
				stringBuilder2.Append("<Span style='border-width:0px; text-align: left; vertical-align:middle; width: 16px; height: 16px'>");
				stringBuilder2.Append("</Span>");
				stringBuilder2.Append("<Span style='text-align: left; vertical-align:bottom; width: 10px; height: 16px'>&nbsp;");
				stringBuilder2.Append("</Span>");
				stringBuilder2.Append("<Span style='text-align: right; vertical-align:bottom; width: 40px; height: 16px'>");
				stringBuilder2.Append(FormatRunningTime(runningTime));
				stringBuilder2.Append("</Span>");
				stringBuilder2.Append("<Span style='text-align: left; vertical-align:bottom; width: 10px; height: 16px'>&nbsp;");
				stringBuilder2.Append("</Span>");
				stringBuilder2.Append("<Span style='text-align: left; vertical-align:bottom; height: 16px'>");
				stringBuilder2.Append(GetDescription(action, Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageStatusType.InProgress));
				stringBuilder2.Append("</Span>");
				stringBuilder2.Append(value3);
				htmlTextWriter.Write(stringBuilder2.ToString());
			}
			else
			{
				StringBuilder stringBuilder3 = new StringBuilder();
				stringBuilder3.Append("<Span style='border-width:0px; text-align: left; vertical-align:middle; width: 16px; height: 16px'>");
				stringBuilder3.Append("</Span>");
				stringBuilder3.Append("<Span style='text-align: left; vertical-align:bottom; width: 10px; height: 16px'>&nbsp;");
				stringBuilder3.Append("</Span>");
				stringBuilder3.Append("<Span style='text-align: right; vertical-align:bottom; width: 40px; height: 16px'>");
				stringBuilder3.Append("</Span>");
				stringBuilder3.Append("<Span style='text-align: left; vertical-align:bottom; width: 10px; height: 16px'>&nbsp;");
				stringBuilder3.Append("</Span>");
				stringBuilder3.Append("<Span style='text-align: left; vertical-align:bottom; height: 16px'>");
				stringBuilder3.Append(GetDescription(action, Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageStatusType.YetToConfigure));
				stringBuilder3.Append("</Span>");
				htmlTextWriter.Write(stringBuilder3.ToString());
			}
			htmlTextWriter.RenderEndTag();
			htmlTextWriter.RenderEndTag();
		}
		htmlTextWriter.RenderEndTag();
		stringBuilder.Append(stringWriter.GetStringBuilder().ToString());
		return stringBuilder.ToString();
	}

	private static string FormatRunningTime(TimeSpan runningTime)
	{
		int num = runningTime.Seconds;
		if ((int)runningTime.TotalMinutes == 0)
		{
			num = Math.Max(1, num);
		}
		return string.Format(CultureInfo.InvariantCulture, "{0}:{1:D2}", new object[2]
		{
			(int)runningTime.TotalMinutes,
			num
		});
	}

	internal string GetFailureText(Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId state)
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(GetProgressFailureStartingDescription());
		StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		HtmlTextWriter htmlTextWriter = new HtmlTextWriter(stringWriter);
		htmlTextWriter.RenderBeginTag(HtmlTextWriterTag.Ol);
		foreach (Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId action in actionList)
		{
			if (action != state)
			{
				htmlTextWriter.RenderBeginTag(HtmlTextWriterTag.Div);
				htmlTextWriter.RenderBeginTag(HtmlTextWriterTag.Li);
				string value = "<img src='" + ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "kpinormal-0.GIF") + "' style='border-width:0px;' width='16px' height='16px' />";
				htmlTextWriter.Write("<Span style='border-width:0px; text-align: left; vertical-align:middle; width: 16px; height: 16px'>");
				htmlTextWriter.Write(value);
				htmlTextWriter.Write("</Span>");
				htmlTextWriter.Write("<Span style='text-align: left; vertical-align:bottom; width: 10px; height: 16px'>&nbsp;");
				htmlTextWriter.Write("</Span>");
				htmlTextWriter.Write("<Span style='text-align: right; vertical-align:bottom; width: 40px; height: 16px'>");
				if (SearchConfigWizardOM.ContainsProvisionTime(action))
				{
					htmlTextWriter.Write(FormatRunningTime(SearchConfigWizardOM.GetProvisionTime(action)));
				}
				htmlTextWriter.Write("</Span>");
				htmlTextWriter.Write("<Span style='text-align: left; vertical-align:bottom; width: 10px; height: 16px'>&nbsp;");
				htmlTextWriter.Write("</Span>");
				htmlTextWriter.Write("<Span style='text-align: left; vertical-align:bottom; height: 16px'>");
				htmlTextWriter.Write(GetDescription(action, Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageStatusType.Complete));
				htmlTextWriter.Write("</Span>");
				htmlTextWriter.RenderEndTag();
				htmlTextWriter.RenderEndTag();
				continue;
			}
			break;
		}
		htmlTextWriter.RenderBeginTag(HtmlTextWriterTag.Div);
		htmlTextWriter.RenderBeginTag(HtmlTextWriterTag.Li);
		stringBuilder.Append(stringWriter.GetStringBuilder().ToString());
		string value2 = "<img src='" + ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "KPINORMAL-2.GIF") + "' style='border-width:0px;' width='16px' height='16px' />";
		string description = GetDescription(state, Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageStatusType.Failure);
		stringBuilder.Append("<Span style='border-width:0px; text-align: left; vertical-align:middle; width: 16px; height: 16px'>");
		stringBuilder.Append(value2);
		stringBuilder.Append("</Span>");
		stringBuilder.Append("<Span style='text-align: left; vertical-align:bottom; width: 10px; height: 16px'>&nbsp;");
		stringBuilder.Append("</Span>");
		stringBuilder.Append("<Span style='text-align: right; vertical-align:bottom; width: 40px; height: 16px'>");
		if (SearchConfigWizardOM.ContainsProvisionTime(state))
		{
			stringBuilder.Append(FormatRunningTime(SearchConfigWizardOM.GetProvisionTime(state)));
		}
		stringBuilder.Append("</Span>");
		stringBuilder.Append("<Span style='text-align: left; vertical-align:bottom; width: 10px; height: 16px'>&nbsp;");
		stringBuilder.Append("</Span>");
		stringBuilder.Append("<Span style='text-align: left; vertical-align:bottom; height: 16px'>");
		stringBuilder.Append(description);
		return stringBuilder.ToString();
	}

	internal string GetSuccessText()
	{
		StringBuilder stringBuilder = new StringBuilder();
		stringBuilder.Append(GetProgressSuccessStartingDescription());
		StringWriter stringWriter = new StringWriter(CultureInfo.InvariantCulture);
		HtmlTextWriter htmlTextWriter = new HtmlTextWriter(stringWriter);
		htmlTextWriter.RenderBeginTag(HtmlTextWriterTag.Ol);
		foreach (Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId action in actionList)
		{
			htmlTextWriter.RenderBeginTag(HtmlTextWriterTag.Div);
			htmlTextWriter.RenderBeginTag(HtmlTextWriterTag.Li);
			string value = "<img src='" + ResourceFilePath.GetResourceFileUrl(ResourceFileContext.SharedImage, "kpinormal-0.GIF") + "' style='border-width:0px;' width='16px' height='16px' />";
			StringBuilder stringBuilder2 = new StringBuilder();
			stringBuilder2.Append("<Span style='border-width:0px; text-align: left; vertical-align:middle; width: 16px; height: 16px'>");
			stringBuilder2.Append(value);
			stringBuilder2.Append("</Span>");
			stringBuilder2.Append("<Span style='text-align: left; vertical-align:bottom; width: 10px; height: 16px'>&nbsp;");
			stringBuilder2.Append("</Span>");
			stringBuilder2.Append("<Span style='text-align: right; vertical-align:bottom; width: 40px; height: 16px'>");
			if (SearchConfigWizardOM.ContainsProvisionTime(action))
			{
				stringBuilder2.Append(FormatRunningTime(SearchConfigWizardOM.GetProvisionTime(action)));
			}
			stringBuilder2.Append("</Span>");
			stringBuilder2.Append("<Span style='text-align: left; vertical-align:bottom; width: 10px; height: 16px'>&nbsp;");
			stringBuilder2.Append("</Span>");
			stringBuilder2.Append("<Span style='text-align: left; vertical-align:bottom; height: 16px'>");
			stringBuilder2.Append(GetDescription(action, Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageStatusType.Complete));
			stringBuilder2.Append("</Span>");
			htmlTextWriter.Write(stringBuilder2.ToString());
			htmlTextWriter.RenderEndTag();
			htmlTextWriter.RenderEndTag();
		}
		htmlTextWriter.RenderEndTag();
		stringBuilder.Append(stringWriter.GetStringBuilder().ToString());
		return stringBuilder.ToString();
	}

	internal static Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId GetStageId(string stageId)
	{
		for (int i = 1; i < 4; i++)
		{
			Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId searchConfigWizardFinishStageId = (Microsoft.Office.Server.Search.Administration.SearchConfigWizardFinishStageId)i;
			if (string.Equals(searchConfigWizardFinishStageId.ToString(), stageId))
			{
				return searchConfigWizardFinishStageId;
			}
		}
		ULS.SendTraceTag(1684892472u, ULSCat.msoulscat_SEARCH_Admin, ULSTraceLevel.High, "GetStageId finds stageId out of range.");
		throw new ArgumentOutOfRangeException("stageId", stageId, string.Empty);
	}
}
