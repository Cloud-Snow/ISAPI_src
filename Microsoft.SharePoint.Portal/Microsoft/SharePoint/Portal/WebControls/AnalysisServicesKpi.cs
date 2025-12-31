using System;
using System.Collections;
using System.Collections.Generic;
using System.Globalization;
using Microsoft.AnalysisServices.AdomdClient;
using Microsoft.Office.Server.Diagnostics;
using Microsoft.SharePoint.WebPartPages;

namespace Microsoft.SharePoint.Portal.WebControls;

internal class AnalysisServicesKpi : Kpi
{
	private CubeDef cube;

	private AdomdConnection connection;

	public override bool SupportsFiltering => true;

	public bool IncludeHierarchy
	{
		get
		{
			object obj = base.ListItem[new Guid("F6DF49EC-807B-4d40-A7DA-A17684121F92")];
			if (obj != null)
			{
				return (bool)obj;
			}
			return false;
		}
	}

	public string KpiName
	{
		get
		{
			object obj = base.ListItem[new Guid("291AACDA-4CFB-4d59-968B-5E2EA0C9EAB7")];
			if (obj != null)
			{
				return (string)obj;
			}
			return string.Empty;
		}
	}

	private CubeDef Cube
	{
		get
		{
			EnsureConnectionAndCube();
			return cube;
		}
	}

	private AdomdConnection Connection => connection;

	public AnalysisServicesKpi(SPListItem item)
		: base(item)
	{
	}

	protected override IEnumerable<ConsumerParameter> GetConsumerParameters()
	{
		CubeDef cube;
		try
		{
			cube = Cube;
		}
		catch (ArgumentException ex)
		{
			ULS.SendExceptionTag(946433379u, ULSCat.msoulscat_SPS_BusinessData, ex, "Could not determine the set of filterable parameters for the Analysis Services KPI based on list {0}, item Id {1}", base.ListItem.ParentList.DefaultViewUrl, base.ListItem.ID.ToString(CultureInfo.InvariantCulture));
			cube = null;
		}
		if (!(cube != null))
		{
			yield break;
		}
		DimensionCollection.Enumerator enumerator = Cube.Dimensions.GetEnumerator();
		try
		{
			while (enumerator.MoveNext())
			{
				Dimension dim = enumerator.Current;
				HierarchyCollection.Enumerator enumerator2 = dim.Hierarchies.GetEnumerator();
				try
				{
					while (enumerator2.MoveNext())
					{
						Hierarchy hierarchy = enumerator2.Current;
						yield return new ConsumerParameter(hierarchy.UniqueName, ConsumerParameterCapabilities.SupportsAllValue | ConsumerParameterCapabilities.SupportsEmptyValue | ConsumerParameterCapabilities.SupportsMultipleValues);
					}
				}
				finally
				{
				}
			}
		}
		finally
		{
		}
	}

	private void EnsureConnectionAndCube()
	{
		KPIConsts.ODCData oDCData = KPIHelper.GetODCData(base.DataSource);
		KPIHelper.OpenConnectionAndCube(oDCData, out connection, out cube);
	}

	public override KPIConsts.KPIData CalculateKpiData(KpiFilterProvider filterProvider, string multiColumnParameter, string multiColumnParameterValue)
	{
		KPIConsts.KPIData kPIData = new KPIConsts.KPIData();
		kPIData = GetLiveKpiData(KPIHelper.GetODCData(base.DataSource), KpiName, IncludeHierarchy, GetApplicableFilterValues(filterProvider.Filters), GetApplicableScorecardFilterProviders(filterProvider.ScorecardFilters), base.DataSource, multiColumnParameterValue);
		kPIData.DetailLink = base.DisplayFormLinkNoParams;
		return kPIData;
	}

	protected override KPIConsts.KPIData GetCachedKpiData()
	{
		if (!string.IsNullOrEmpty(base.UpdateError))
		{
			throw new ArgumentException(base.UpdateError);
		}
		KPIConsts.KPIData cachedKpiData = base.GetCachedKpiData();
		cachedKpiData.StatusIcon = base.Status;
		return cachedKpiData;
	}

	protected List<IScorecardFilterValues> GetApplicableScorecardFilterProviders(IList<IScorecardFilterValues> scorecardFilters)
	{
		List<IScorecardFilterValues> list = new List<IScorecardFilterValues>();
		foreach (IScorecardFilterValues scorecardFilter in scorecardFilters)
		{
			string strA = PersistableSharePointUri.Create(scorecardFilter.OdcFileName).PersistableUrl.ToString();
			string strB = PersistableSharePointUri.Create(base.DataSource).PersistableUrl.ToString();
			if (string.Compare(strA, strB, StringComparison.OrdinalIgnoreCase) == 0)
			{
				list.Add(scorecardFilter);
			}
		}
		return list;
	}

	private static KPIConsts.KPIData GetLiveKpiData(KPIConsts.ODCData connectionInfo, string kpiName, bool includeChildren, IEnumerable<IFilterValues> filters, IEnumerable<IScorecardFilterValues> scorecardFilters, string odcFilePath, string mcMemberName)
	{
		KPIConsts.KPIData kpiData = new KPIConsts.KPIData();
		KPIHelper.OpenConnectionAndCube(connectionInfo, out var asConnection, out var cubeDef);
		try
		{
			bool filtered = false;
			Microsoft.AnalysisServices.AdomdClient.Kpi kpi;
			try
			{
				kpi = cubeDef.Kpis[kpiName];
			}
			catch (ArgumentException ex)
			{
				asConnection.Close();
				ULS.SendExceptionTag(930115443u, ULSCat.msoulscat_SPS_BusinessData, ex, "Cannot connect to kpi {0} in cube {1}.", kpiName, connectionInfo.Cube);
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_KpiNotFound_AsKpiError_Text));
			}
			if (string.IsNullOrEmpty((string)kpi.Properties["KPI_VALUE"].Value))
			{
				asConnection.Close();
				ULS.SendTraceTag(930115444u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.High, "The AS KPI does not contain value.  Value: {0}.", (string)kpi.Properties["KPI_VALUE"].Value);
				throw new ArgumentException(StringResourceManager.GetString(LocStringId.KpiListWebPart_KpiNotEnoughInformation_AsKpiError_Text));
			}
			MdxKpiCommandBuilder mdxKpiCommandBuilder = new MdxKpiCommandBuilder();
			mdxKpiCommandBuilder.Connection = asConnection;
			List<Dimension> list = new List<Dimension>();
			if (!string.IsNullOrEmpty(mcMemberName))
			{
				mdxKpiCommandBuilder.AddSlice(mcMemberName);
				Member member = (Member)cubeDef.GetSchemaObject(SchemaObjectType.ObjectTypeMember, mcMemberName);
				list.Add(member.ParentLevel.ParentHierarchy.ParentDimension);
			}
			foreach (IFilterValues filter in filters)
			{
				if (filter.ParameterValues == null)
				{
					continue;
				}
				List<string> list2 = new List<string>();
				foreach (string parameterValue in filter.ParameterValues)
				{
					if (!string.IsNullOrEmpty(parameterValue))
					{
						list2.Add(parameterValue);
					}
				}
				if (list2.Count <= 0)
				{
					continue;
				}
				Member member2 = null;
				if (TryGetMemberFromUniqueName(cubeDef, list2[0], out member2))
				{
					Dimension parentDimension = member2.ParentLevel.ParentHierarchy.ParentDimension;
					if (!list.Contains(parentDimension))
					{
						mdxKpiCommandBuilder.AddSlice(list2);
						list.Add(parentDimension);
						filtered = true;
					}
				}
			}
			foreach (IScorecardFilterValues scorecardFilter in scorecardFilters)
			{
				if (scorecardFilter.ParameterMemberUniqueNames == null || scorecardFilter.ParameterMemberUniqueNames.Count <= 0)
				{
					continue;
				}
				Member member3 = null;
				if (TryGetMemberFromUniqueName(cubeDef, scorecardFilter.ParameterMemberUniqueNames[0], out member3))
				{
					Dimension parentDimension2 = member3.ParentLevel.ParentHierarchy.ParentDimension;
					if (!list.Contains(parentDimension2))
					{
						mdxKpiCommandBuilder.AddSlice(scorecardFilter.ParameterMemberUniqueNames);
						list.Add(parentDimension2);
						filtered = true;
					}
				}
			}
			KPIHelper.GetOneKpiData(kpi, mdxKpiCommandBuilder, out kpiData);
			kpiData.Filtered = filtered;
			if (includeChildren)
			{
				Dictionary<string, ArrayList> asKpiParentChild = KPIHelper.getAsKpiParentChild(cubeDef);
				if (asKpiParentChild.ContainsKey(kpiName))
				{
					KPIHelper.GetChildKpis(asKpiParentChild, kpiName, cubeDef, kpiData, mdxKpiCommandBuilder);
				}
			}
		}
		finally
		{
			asConnection.Close();
		}
		return kpiData;
	}

	private static bool TryGetMemberFromUniqueName(CubeDef cube, string uniqueName, out Member member)
	{
		member = null;
		try
		{
			member = (Member)cube.GetSchemaObject(SchemaObjectType.ObjectTypeMember, uniqueName);
		}
		catch (Exception ex)
		{
			ULS.SendExceptionTag(946433380u, ULSCat.msoulscat_SPS_BusinessData, ex, "Could not resolve the string \"{0}\" to a uniquemember on the cube \"{1}\". It's likely that this is string does not adhere to the MDX syntax for specifying uniquemembers.", uniqueName, cube.Name);
			member = null;
		}
		if (member != null && member.ParentLevel.ParentHierarchy.ParentDimension.DimensionType == DimensionTypeEnum.Measure)
		{
			ULS.SendTraceTag(947206247u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Will not use uniquemember \"{0}\" for filtering or displaying multicolumn data in an Analysis Services KPI because this member is from the Measures dimension.", uniqueName);
			member = null;
		}
		return member != null;
	}
}
