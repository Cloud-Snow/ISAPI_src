using System;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.Office.Server.Search.Administration;
using Microsoft.Office.Server.Search.Query;
using Microsoft.SharePoint;
using Microsoft.SharePoint.Administration;
using Microsoft.SharePoint.Search.Extended.Administration;
using Microsoft.SharePoint.Search.Extended.Administration.Schema;

namespace Microsoft.Office.Server.Search.WebControls;

internal class FS14SortProvider : Microsoft.Office.Server.Search.WebControls.SortProvider
{
	public static string DefaultFASTSearchSortXML => "<?xml version=\"1.0\" encoding=\"utf-8\"?><ResultSorting xmlns:xsi=\"http://www.w3.org/2001/XMLSchema-instance\" xmlns:xsd=\"http://www.w3.org/2001/XMLSchema\">   <SortableFields>    <SortableField SupportsSortDirection=\"false\" DefaultSortDirection=\"Ascending\" IsSS14RankProfile=\"false\" IsDefault=\"true\">      <FieldID>default</FieldID>      <Display>true</Display>      <DisplayText>" + Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsSortingRanking) + "</DisplayText>    </SortableField>    <SortableField SupportsSortDirection=\"true\" DefaultSortDirection=\"Ascending\" IsSS14RankProfile=\"false\" IsDefault=\"false\" Type=\"Datetime\">      <FieldID>write</FieldID>      <Display>true</Display>      <DisplayText>" + Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsSortingDate) + "</DisplayText>    </SortableField>  </SortableFields></ResultSorting>";

	public static string GetSortXml()
	{
		ResultSorting resultSorting = new ResultSorting();
		return ResultSorting.GetResultSortingXML(resultSorting);
	}

	internal override ResultSorting GetResultSorting()
	{
		ResultSorting resultSorting = new ResultSorting();
		SchemaContext schemaContext = null;
		try
		{
			schemaContext = GetSchemaContext();
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(1684943975u, ULSCat.msoulscat_SEARCH_Admin, ex);
		}
		if (schemaContext != null)
		{
			try
			{
				FillRankProfiles(schemaContext, resultSorting);
			}
			catch (Exception ex2)
			{
				ULS.SendExceptionTag(1684943976u, ULSCat.msoulscat_SEARCH_Admin, ex2, "Could not retrieve RankProfiles from FAST AdminOM(SchemaOM)!");
				resultSorting.SortableFields.Add(GetDefaultRankProfile());
			}
			try
			{
				FillSortFields(schemaContext, resultSorting);
			}
			catch (Exception ex3)
			{
				ULS.SendExceptionTag(1684943977u, ULSCat.msoulscat_SEARCH_Admin, ex3, "Could not retrieve Sortable Fields from FAST AdminOM(SchemaOM)!");
				resultSorting.SortableFields.Add(GetDefaultSortableFields());
			}
		}
		else
		{
			resultSorting.SortableFields.Add(GetDefaultRankProfile());
			resultSorting.SortableFields.Add(GetDefaultSortableFields());
		}
		return resultSorting;
	}

	private static void FillRankProfiles(SchemaContext sc, ResultSorting rs)
	{
		foreach (RankProfile allRankProfile in sc.Schema.AllRankProfiles)
		{
			rs.SortableFields.Add(new SortableField
			{
				DefaultSortDirection = SortDirection.Ascending,
				FieldID = allRankProfile.Name,
				DisplayText = allRankProfile.Name,
				IsSS14RankProfile = false,
				SupportsSortDirection = false
			});
		}
	}

	private static void FillSortFields(SchemaContext sc, ResultSorting rs)
	{
		foreach (Microsoft.SharePoint.Search.Extended.Administration.Schema.ManagedProperty allManagedProperty in sc.Schema.AllManagedProperties)
		{
			if (allManagedProperty.SortableType == ManagedPropertySortableType.SortableEnabled || allManagedProperty.SortableType == ManagedPropertySortableType.LatentSortable)
			{
				rs.SortableFields.Add(new SortableField
				{
					DefaultSortDirection = SortDirection.Ascending,
					FieldID = allManagedProperty.Name,
					DisplayText = allManagedProperty.Name,
					IsSS14RankProfile = false,
					SupportsSortDirection = true,
					Type = allManagedProperty.Type
				});
			}
		}
	}

	private static SortableField GetDefaultRankProfile()
	{
		SortableField sortableField = new SortableField();
		sortableField.Display = false;
		sortableField.DisplayText = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsSortingRanking);
		sortableField.FieldID = "default";
		sortableField.SupportsSortDirection = false;
		return sortableField;
	}

	private static SortableField GetDefaultSortableFields()
	{
		SortableField sortableField = new SortableField();
		sortableField.DefaultSortDirection = SortDirection.Ascending;
		sortableField.Display = true;
		sortableField.DisplayText = Microsoft.Office.Server.Search.StringResourceManager.GetString(Microsoft.Office.Server.Search.LocStringId.SearchResultsSortingDate);
		sortableField.FieldID = "datetime";
		sortableField.SupportsSortDirection = true;
		return sortableField;
	}

	private static SchemaContext GetSchemaContext()
	{
		SPServiceContext current = SPServiceContext.Current;
		SPServiceApplicationProxy defaultProxy = current.GetDefaultProxy(typeof(SearchServiceApplicationProxy));
		SearchServiceApplicationProxy searchServiceApplicationProxy = defaultProxy as SearchServiceApplicationProxy;
		if (null != searchServiceApplicationProxy && searchServiceApplicationProxy.FASTAdminProxy != null)
		{
			return searchServiceApplicationProxy.FASTAdminProxy.SchemaContext;
		}
		return null;
	}
}
