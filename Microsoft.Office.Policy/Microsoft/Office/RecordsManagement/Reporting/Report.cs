using System;
using System.Collections;
using System.Globalization;
using System.IO;
using Microsoft.Office.RecordsManagement.Internal;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint;

namespace Microsoft.Office.RecordsManagement.Reporting;

/// <summary>Represents an audit or a workflow report.</summary>
public class Report : ReportBase, IReportingGalleryReport
{
	private SPListItem m_itemMetadata;

	private SPListItem m_itemTemplate;

	private GhostExcelTemplateReport m_ghostedReport;

	protected internal sealed override string DefaultReportName
	{
		get
		{
			if (m_ghostedReport == null)
			{
				return GetMetadataStringField(ReportingGallery.Fields.ReportName);
			}
			return m_ghostedReport.DefaultReportName;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public sealed override string Description
	{
		get
		{
			if (m_ghostedReport == null)
			{
				return GetMetadataStringField(ReportingGallery.Fields.Description);
			}
			return m_ghostedReport.Description;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string IconUrl
	{
		get
		{
			if (m_ghostedReport == null)
			{
				return GetMetadataStringField(ReportingGallery.Fields.IconUrl);
			}
			return m_ghostedReport.IconUrl;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public Guid TemplateId
	{
		get
		{
			if (m_ghostedReport != null)
			{
				throw new InvalidOperationException();
			}
			return new Guid(GetMetadataStringField(ReportingGallery.Fields.TemplateId));
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public Guid Id
	{
		get
		{
			if (m_ghostedReport == null)
			{
				return m_itemMetadata.UniqueId;
			}
			return m_ghostedReport.Id;
		}
	}

	/// <summary>Represents the category of a report: auditing or workflow.</summary>
	public string Category
	{
		get
		{
			if (m_ghostedReport == null)
			{
				return GetMetadataStringField(ReportingGallery.Fields.Category);
			}
			return m_ghostedReport.Category;
		}
	}

	/// <summary>Gets the subcategory of the report. </summary>
	/// <returns>A string specifying the subcategory of the report.</returns>
	public string Subcategory
	{
		get
		{
			if (m_ghostedReport == null)
			{
				return GetMetadataStringField(ReportingGallery.Fields.Subcategory);
			}
			return m_ghostedReport.Subcategory;
		}
	}

	/// <summary>Gets the locale in which to generate the report.</summary>
	/// <returns>The locale identifier (ID) for the report.</returns>
	public CultureInfo Locale
	{
		get
		{
			if (m_ghostedReport == null)
			{
				return new CultureInfo((int)m_itemMetadata[ReportingGallery.m_rgguidFieldIds[6]]);
			}
			return CultureInfo.InvariantCulture;
		}
	}

	/// <summary>Gets the default query parameters for the report.</summary>
	/// <returns>A hash table containing the default query parameters for the report.</returns>
	public sealed override Hashtable DefaultQuery
	{
		get
		{
			if (m_ghostedReport == null)
			{
				return ReportingGallery.DeserializeQuery(GetMetadataStringField(ReportingGallery.Fields.DefaultQuery));
			}
			return m_ghostedReport.DefaultQuery;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public sealed override string QueryAssembly
	{
		get
		{
			if (m_ghostedReport == null)
			{
				return GetMetadataStringField(ReportingGallery.Fields.QueryAssembly);
			}
			return m_ghostedReport.QueryAssembly;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public sealed override string QueryClass
	{
		get
		{
			if (m_ghostedReport == null)
			{
				return GetMetadataStringField(ReportingGallery.Fields.QueryClass);
			}
			return m_ghostedReport.QueryClass;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public string QueryBuilder
	{
		get
		{
			if (m_ghostedReport == null)
			{
				return GetMetadataStringField(ReportingGallery.Fields.QueryBuilder);
			}
			return m_ghostedReport.QueryBuilder;
		}
	}

	/// <summary>Gets the default injection parameters for the report.</summary>
	/// <returns>A hash table containing the default injection parameters for the report.</returns>
	public sealed override Hashtable DefaultInjectionParameters
	{
		get
		{
			if (m_ghostedReport == null)
			{
				return ReportingGallery.DeserializeInjectionParameters(GetMetadataStringField(ReportingGallery.Fields.DefaultInjectionParameters));
			}
			return m_ghostedReport.DefaultInjectionParameters;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public sealed override string InjectionAssembly
	{
		get
		{
			if (m_ghostedReport == null)
			{
				return GetMetadataStringField(ReportingGallery.Fields.InjectionAssembly);
			}
			return m_ghostedReport.InjectionAssembly;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public sealed override string InjectionClass
	{
		get
		{
			if (m_ghostedReport == null)
			{
				return GetMetadataStringField(ReportingGallery.Fields.InjectionClass);
			}
			return m_ghostedReport.InjectionClass;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public sealed override string HttpContentType
	{
		get
		{
			if (m_ghostedReport == null)
			{
				return GetMetadataStringField(ReportingGallery.Fields.HttpContentType);
			}
			return m_ghostedReport.HttpContentType;
		}
	}

	/// <summary>This member is reserved for internal use and is not intended to be used directly from your code.</summary>
	public sealed override byte[] Template
	{
		get
		{
			if (m_ghostedReport == null)
			{
				return m_itemTemplate.File.OpenBinary();
			}
			return m_ghostedReport.Template;
		}
	}

	/// <summary>Specifies the extension of the file created for the report.</summary>
	/// <returns>A string specifying the extension of the file created for the report.</returns>
	public sealed override string TemplateExtension
	{
		get
		{
			if (m_ghostedReport == null)
			{
				return Path.GetExtension(m_itemTemplate.File.Url);
			}
			return m_ghostedReport.TemplateExtension;
		}
	}

	/// <summary>Initializes an instance of a report.</summary>
	/// <param name="site">The collection of sites to be included in the <see cref="Microsoft.Office.RecordsManagement.Reporting.Report" />.
	/// </param>
	/// <param name="name">A string that contains the name of the <see cref="Microsoft.Office.RecordsManagement.Reporting.Report" />.
	/// </param>
	/// <param name="category">A string that contains the category of a report: auditing or workflow.
	///
	/// </param>
	/// <param name="subcategory">A string that contains the subcategory of the <see cref="Microsoft.Office.RecordsManagement.Reporting.Report" />.
	/// </param>
	/// <param name="locale">An unsigned 32-bit integer that specifies the identifier (ID) of the System.Globalization.CultureInfo object representing the localization information for the <see cref="Microsoft.Office.RecordsManagement.Reporting.Report" />.</param>
	public Report(SPSite site, string name, string category, string subcategory, CultureInfo locale)
		: base(site)
	{
		ReportingGallery reportingGallery = new ReportingGallery(site);
		m_itemMetadata = reportingGallery.GetGalleryItem(name, category, subcategory, locale);
		if (m_itemMetadata == null)
		{
			m_ghostedReport = reportingGallery.GetGhostedReportByCategoryAndName(name, category, subcategory);
			if (m_ghostedReport == null)
			{
				throw new FileNotFoundException(string.Join(" - ", category, subcategory, name));
			}
			return;
		}
		try
		{
			m_itemTemplate = reportingGallery.GetTemplate(TemplateId);
		}
		catch (Exception ex)
		{
			ULSEvent.eventDlcRptCantLoadTemplate_sss.Send(TemplateId.ToString("B", CultureInfo.InvariantCulture), base.ReportName, ex.ToString());
			throw;
		}
	}

	/// <summary>Initializes an instance of a report.</summary>
	/// <param name="site">The collection of sites to be included in the <see cref="Microsoft.Office.RecordsManagement.Reporting.Report" />.</param>
	/// <param name="reportId">A GUID that identifies the <see cref="Microsoft.Office.RecordsManagement.Reporting.Report" />.</param>
	public Report(SPSite site, Guid reportId)
		: base(site)
	{
		ReportingGallery reportingGallery = new ReportingGallery(site);
		m_itemMetadata = reportingGallery.GetGalleryItem(reportId);
		if (m_itemMetadata == null)
		{
			m_ghostedReport = reportingGallery.GetGhostedReportById(reportId);
			if (m_ghostedReport == null)
			{
				throw new FileNotFoundException(reportId.ToString());
			}
			return;
		}
		try
		{
			m_itemTemplate = reportingGallery.GetTemplate(TemplateId);
		}
		catch (Exception ex)
		{
			ULSEvent.eventDlcRptCantLoadTemplate_sss.Send(TemplateId.ToString("B", CultureInfo.InvariantCulture), base.ReportName, ex.ToString());
			throw;
		}
	}

	internal Report(ReportingGallery rg, SPListItem itemMetadata)
		: base(itemMetadata?.Web.Site)
	{
		m_itemMetadata = itemMetadata;
		if (m_itemMetadata == null)
		{
			throw new ArgumentNullException("itemMetadata");
		}
		try
		{
			m_itemTemplate = rg.GetTemplate(TemplateId);
		}
		catch (Exception ex)
		{
			ULSEvent.eventDlcRptCantLoadTemplate_sss.Send(TemplateId.ToString("B", CultureInfo.InvariantCulture), base.ReportName, ex.ToString());
			throw;
		}
	}

	internal Report(GhostExcelTemplateReport ghostedReport)
		: base(ghostedReport?.Site)
	{
		if (ghostedReport == null)
		{
			throw new ArgumentNullException("ghostedReport");
		}
		m_ghostedReport = ghostedReport;
	}

	private string GetMetadataStringField(ReportingGallery.Fields fieldId)
	{
		return m_itemMetadata[ReportingGallery.m_rgguidFieldIds[(int)fieldId]]?.ToString();
	}

	internal sealed override Stream GetTemplateStream()
	{
		if (m_ghostedReport == null)
		{
			return m_itemTemplate.File.OpenBinaryStream();
		}
		return m_ghostedReport.GetTemplateStream();
	}

	/// <summary>Generates a report.</summary>
	/// <returns>An encoded XML byte array containing the report.</returns>
	/// <param name="query">A hash table containing the static field names and values used in this report. You should use the AuditReport and WorkflowReport classes to generate this hash table.</param>
	[Obsolete("Please use GetReportData.", false)]
	public byte[] Generate(Hashtable query)
	{
		try
		{
			using IReportData reportData = GetReportData(query);
			if (reportData.GenerateNextReport())
			{
				ULSEvent.eventDlcRptReportIncomplete_s.Send(base.ReportName);
			}
			return reportData.GetBytes();
		}
		catch (OutOfMemoryException innerEx)
		{
			throw new SPException(PolicyResourceManager.GetString(PolicyResourceManager.Ids.Reporting_Err_TooManyResults, CultureInfo.CurrentUICulture), innerEx);
		}
	}
}
