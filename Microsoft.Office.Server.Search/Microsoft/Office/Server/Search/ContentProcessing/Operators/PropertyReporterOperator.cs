using System;
using System.Collections.Generic;
using Microsoft.Ceres.Evaluation.DataModel.Types;
using Microsoft.Ceres.Evaluation.Operators;
using Microsoft.Ceres.Evaluation.Operators.Graphs;
using Microsoft.Ceres.Evaluation.Operators.PlugIns;
using Microsoft.Ceres.Evaluation.Operators.Utilities;

namespace Microsoft.Office.Server.Search.ContentProcessing.Operators;

[Operator("PropertyReporter", MaxOutputCount = 1, MinOutputCount = 1)]
[Serializable]
public class PropertyReporterOperator : TypedOperatorBase<PropertyReporterOperator>
{
	[Property(Name = "applicationName")]
	public string ApplicationName { get; set; }

	[Property(Name = "serviceName")]
	public string ServiceName { get; set; }

	[Property(Name = "tenantIdField")]
	public string TenantIdField { get; set; }

	[Property(Name = "SchemaCacheSize", Description = "Optional. Maximum number of schemas cached per noderunner. Default value is 512.", DisplayName = "Max Cached Schema Count (#number of items)")]
	public int SchemaCacheSize { get; set; }

	[Property(Name = "ManagedPropertiesCacheSize", Description = "Optional. Number of first level dictionaries used to cache managed properties for individual schemas. Default value is 20.", DisplayName = "Managed Properties First Level Cache Size (#number of dictionaries)")]
	public int ManagedPropertiesFirstLevelCacheSize { get; set; }

	[Property(Name = "CrawledPropertiesCacheSize", Description = "Optional. Number of first level dictionaries used to cache crawled properties for individual schemas. Default values is 50.", DisplayName = "Crawled Properties First Level Cache Size (#number of dictionaries)")]
	public int CrawledPropertiesFirstLevelCacheSize { get; set; }

	public PropertyReporterOperator()
	{
		SchemaCacheSize = 512;
		ManagedPropertiesFirstLevelCacheSize = 20;
		CrawledPropertiesFirstLevelCacheSize = 50;
	}

	protected override void ValidateAndType(OperatorStatus status, IList<Edge> inputEdges)
	{
		if (!string.IsNullOrEmpty(TenantIdField))
		{
			ValidationUtils.ValidateTypedInputFieldExistence(status, TenantIdField, BuiltInTypes.GuidType, inputEdges);
		}
		ValidationUtils.ValidatePropertyInRange(status, SchemaCacheSize, 1, 10000, "SchemaCacheSize");
		ValidationUtils.ValidatePropertyInRange(status, ManagedPropertiesFirstLevelCacheSize, 1, 3000, "ManagedPropertiesFirstLevelCacheSize");
		ValidationUtils.ValidatePropertyInRange(status, CrawledPropertiesFirstLevelCacheSize, 1, 3000, "CrawledPropertiesFirstLevelCacheSize");
		status.SetSingleOutput((inputEdges != null && inputEdges.Count == 1) ? inputEdges[0].RecordSetType : null);
	}
}
