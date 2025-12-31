using System;
using System.Collections.Generic;
using System.Globalization;
using System.IO;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

internal class SharePointKpi : Kpi, IDisposable
{
	private bool disposed;

	private string valueExpressionOption;

	private string valueExpressionColumn;

	private SPWeb web;

	private SPList list;

	public bool PercentExpression
	{
		get
		{
			object obj = base.ListItem[new Guid("D43E8A19-F4F3-4e6a-B8C1-02E972C3ED6F")];
			if (obj != null)
			{
				return (bool)obj;
			}
			return false;
		}
		set
		{
			base.ListItem[new Guid("D43E8A19-F4F3-4e6a-B8C1-02E972C3ED6F")] = value;
		}
	}

	public Guid ListViewGuid
	{
		get
		{
			string text = base.ListItem[new Guid("2C7DB8AF-02B0-4177-B77F-15C942C08427")] as string;
			Guid result = Guid.Empty;
			if (!string.IsNullOrEmpty(text))
			{
				try
				{
					result = new Guid(text);
				}
				catch (ArgumentException ex)
				{
					ULS.SendExceptionTag(946108528u, ULSCat.msoulscat_SPS_BusinessData, ex, "Could not retrieve the ID of the view to which the SharePoint KPI is bound. KPI is ID {0} in ist {1}", base.ListItem.ID.ToString(CultureInfo.InvariantCulture), List.DefaultViewUrl);
				}
			}
			return result;
		}
	}

	public string ListViewName
	{
		get
		{
			object obj = base.ListItem[new Guid("FC315A3F-6979-4da9-B5D5-3DC325556603")] as string;
			if (obj != null)
			{
				return (string)obj;
			}
			return string.Empty;
		}
	}

	public string ValueExpression
	{
		get
		{
			object obj = base.ListItem[new Guid("93DF9772-1E34-40c5-8C54-4BF3CDD56B34")] as string;
			if (obj != null)
			{
				return (string)obj;
			}
			return string.Empty;
		}
	}

	public string ValueExpressionColumn
	{
		get
		{
			InflateValueExpression();
			return valueExpressionColumn;
		}
	}

	public string ValueExpressionOption
	{
		get
		{
			InflateValueExpression();
			return valueExpressionOption;
		}
	}

	public override bool SupportsFiltering => true;

	private SPList List
	{
		get
		{
			bool catchAccessDeniedException = SPSecurity.CatchAccessDeniedException;
			try
			{
				SPSecurity.CatchAccessDeniedException = false;
				if (list == null)
				{
					using SPSite sPSite = new SPSite(base.DataSource);
					web = sPSite.OpenWeb();
					list = web.GetList(base.DataSource);
					KPIHelper.RegisterWebForClosingOnSessionEnd(web);
				}
			}
			catch (UnauthorizedAccessException)
			{
			}
			finally
			{
				SPSecurity.CatchAccessDeniedException = catchAccessDeniedException;
			}
			return list;
		}
	}

	public SharePointKpi(SPListItem item)
		: base(item)
	{
	}

	~SharePointKpi()
	{
		Dispose(disposing: false);
	}

	void IDisposable.Dispose()
	{
		Dispose(disposing: true);
		GC.SuppressFinalize(this);
	}

	protected virtual void Dispose(bool disposing)
	{
		if (disposed || !disposing)
		{
			return;
		}
		list = null;
		if (web != null)
		{
			KPIHelper.UnRegisterWebForClosingOnSessionEnd(web);
			SPSecurity.RunWithElevatedPrivileges(delegate
			{
				web.Close();
			});
			web = null;
		}
		disposed = true;
	}

	private void InflateValueExpression()
	{
		if (string.IsNullOrEmpty(valueExpressionOption) || string.IsNullOrEmpty(valueExpressionColumn))
		{
			string valueExpression = ValueExpression;
			int num = valueExpression.IndexOf(";", StringComparison.Ordinal);
			if (num < 0)
			{
				ULS.SendTraceTag(959734578u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "The aggregation value: {0} is not correct.  There is no ';'.", valueExpression);
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_AggregationDataNotcorrect_SpKpiError_Text));
			}
			valueExpressionOption = valueExpression.Substring(0, num);
			string text = valueExpression.Substring(checked(num + 1));
			num = text.LastIndexOf(":", StringComparison.Ordinal);
			if (num < 0)
			{
				ULS.SendTraceTag(959734579u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "The aggregation value column: {0} is not correct.  There is no ':'.", text);
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_AggregationDataNotcorrect_SpKpiError_Text));
			}
			valueExpressionColumn = text.Remove(num);
		}
	}

	public override KPIConsts.KPIData CalculateKpiData(KpiFilterProvider filterProvider, string multiColumnParameter, string multiColumnParameterValue)
	{
		KPIConsts.KPIData kPIData = null;
		kPIData = new KPIConsts.KPIData();
		kPIData.Name = base.Title;
		kPIData.Description = base.Description;
		kPIData.Goal = base.Goal;
		kPIData.Warning = base.Warning;
		string camlWhereExpressionFromFilters = GetCamlWhereExpressionFromFilters(filterProvider);
		kPIData.Value = KPIHelper.GetValueFromList(base.ListItem, camlWhereExpressionFromFilters, out var isFiltered, multiColumnParameter, multiColumnParameterValue);
		kPIData.Filtered = isFiltered;
		kPIData.StatusIcon = KPIHelper.getIcon(kPIData.Value, kPIData.Goal, base.Warning, base.LowerValuesAreBetter);
		if (PercentExpression)
		{
			kPIData.Value = Math.Round(kPIData.Value, 2);
			kPIData.FormatString = StringResourceManager.GetString(LocStringId.KpiListWebPart_Percent_FormatText);
		}
		else if (!string.IsNullOrEmpty(ValueExpression))
		{
			SPField fieldByInternalName = List.Fields.GetFieldByInternalName(ValueExpressionColumn);
			SPFieldCalculated sPFieldCalculated = fieldByInternalName as SPFieldCalculated;
			if (fieldByInternalName is SPFieldCurrency sPFieldCurrency)
			{
				int lcid = sPFieldCurrency.CurrencyLocaleId;
				SPNumberFormatTypes numberFormat = sPFieldCurrency.DisplayFormat;
				kPIData.FormatProvider = (double value) => SPFieldCurrency.GetFieldValueAsText(value, CultureInfo.CurrentCulture, lcid, numberFormat);
			}
			else if (sPFieldCalculated != null && sPFieldCalculated.OutputType == SPFieldType.Currency)
			{
				int lcid2 = sPFieldCalculated.CurrencyLocaleId;
				SPNumberFormatTypes numberFormat2 = sPFieldCalculated.DisplayFormat;
				kPIData.FormatProvider = (double value) => SPFieldCurrency.GetFieldValueAsText(value, CultureInfo.CurrentCulture, lcid2, numberFormat2);
			}
			else if (fieldByInternalName is SPFieldNumber sPFieldNumber)
			{
				bool asPercent = sPFieldNumber.ShowAsPercentage;
				SPNumberFormatTypes numberFormat3 = sPFieldNumber.DisplayFormat;
				kPIData.FormatProvider = (double value) => SPFieldNumber.GetFieldValueAsText(value, CultureInfo.CurrentCulture, asPercent, numberFormat3);
			}
			else if (sPFieldCalculated != null && (sPFieldCalculated.OutputType == SPFieldType.Number || sPFieldCalculated.OutputType == SPFieldType.Integer))
			{
				bool asPercent2 = sPFieldCalculated.ShowAsPercentage;
				SPNumberFormatTypes numberFormat4 = sPFieldCalculated.DisplayFormat;
				kPIData.FormatProvider = (double value) => SPFieldNumber.GetFieldValueAsText(value, CultureInfo.CurrentCulture, asPercent2, numberFormat4);
			}
		}
		kPIData.DetailLink = base.DisplayFormLinkNoParams;
		return kPIData;
	}

	protected override IEnumerable<ConsumerParameter> GetConsumerParameters()
	{
		List<ConsumerParameter> list = new List<ConsumerParameter>();
		try
		{
			if (List != null)
			{
				SPFieldCollection fields = this.list.Fields;
				foreach (SPField item in fields)
				{
					if (!SharePointFilterUtil.IgnoreField(item) && item.Filterable)
					{
						list.Add(new ConsumerParameter(item.Title, ConsumerParameterCapabilities.SupportsAllValue | ConsumerParameterCapabilities.SupportsEmptyValue | ConsumerParameterCapabilities.SupportsMultipleValues));
					}
				}
			}
		}
		catch (FileNotFoundException)
		{
		}
		return list;
	}

	private string GetCamlWhereExpressionFromFilters(KpiFilterProvider filterProvider)
	{
		string text = string.Empty;
		if (filterProvider != null)
		{
			foreach (IFilterValues applicableFilterValue in GetApplicableFilterValues(filterProvider.Filters))
			{
				if (applicableFilterValue.ParameterValues == null)
				{
					continue;
				}
				SPField sPField = List.Fields[applicableFilterValue.ParameterName];
				string fieldNameAndType = sPField.InternalName + ":" + KPIHelper.GetFieldTypeAsString(sPField);
				string text2 = string.Empty;
				foreach (string parameterValue in applicableFilterValue.ParameterValues)
				{
					if (string.IsNullOrEmpty(text2))
					{
						text2 = KPIHelper.BuildOneItem(fieldNameAndType, parameterValue, "IsEqualTo");
						continue;
					}
					string query = KPIHelper.BuildOneItem(fieldNameAndType, parameterValue, "IsEqualTo");
					text2 = KPIHelper.CombineItems(text2, query, "Or");
				}
				text = ((!string.IsNullOrEmpty(text)) ? KPIHelper.CombineItems(text, text2, "And") : text2);
			}
		}
		return text;
	}
}
