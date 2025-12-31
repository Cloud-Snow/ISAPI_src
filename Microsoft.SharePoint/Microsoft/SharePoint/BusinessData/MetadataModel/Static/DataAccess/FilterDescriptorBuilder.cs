using System;
using System.Reflection;
using System.Security.Permissions;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.SharePoint.BusinessData.Infrastructure;
using Microsoft.SharePoint.BusinessData.Runtime;
using Microsoft.SharePoint.BusinessData.SharedService;
using Microsoft.SharePoint.Diagnostics;

namespace Microsoft.SharePoint.BusinessData.MetadataModel.Static.DataAccess;

internal class FilterDescriptorBuilder : MetadataObjectBuilder
{
	private static Type filterDescriptorType = typeof(FilterDescriptor);

	private static FieldInfo methodField = filterDescriptorType.GetField("method", BindingFlags.Instance | BindingFlags.NonPublic);

	private static FieldInfo filterTypeField = filterDescriptorType.GetField("filterType", BindingFlags.Instance | BindingFlags.NonPublic);

	private static FieldInfo filterImplTypeField = filterDescriptorType.GetField("filterImplType", BindingFlags.Instance | BindingFlags.NonPublic);

	private static FieldInfo filterFieldField = filterDescriptorType.GetField("filterField", BindingFlags.Instance | BindingFlags.NonPublic);

	internal FilterDescriptorBuilder()
	{
	}

	[ReflectionPermission(SecurityAction.Assert, Flags = ReflectionPermissionFlag.MemberAccess)]
	internal override void MaterializeInto(MetadataObject mo, MetadataObjectStruct mds)
	{
		FilterDescriptorStruct filterDescriptorStruct = mds as FilterDescriptorStruct;
		base.MaterializeInto(mo, filterDescriptorStruct);
		if (filterDescriptorStruct.MethodId < 1)
		{
			throw new InvalidMetadataObjectException(mo, "MethodId", ExceptionHelper.Instance);
		}
		methodField.SetValue(mo, Method.GetById(filterDescriptorStruct.MethodId, mo.MetadataCatalog.MaterializerFactory));
		filterFieldField.SetValue(mo, filterDescriptorStruct.FilterField);
		FilterType filterType = filterDescriptorStruct.FilterType;
		filterTypeField.SetValue(mo, filterType);
		Type value = null;
		switch (filterType)
		{
		case FilterType.Comparison:
			value = typeof(ComparisonFilter);
			break;
		case FilterType.LastId:
			value = typeof(LastIdFilter);
			break;
		case FilterType.Limit:
			value = typeof(LimitFilter);
			break;
		case FilterType.PageNumber:
			value = typeof(PageNumberFilter);
			break;
		case FilterType.Password:
			value = typeof(PasswordCredentialFilter);
			break;
		case FilterType.SsoTicket:
			value = typeof(SsoTicketFilter);
			break;
		case FilterType.UserContext:
			value = typeof(UserContextFilter);
			break;
		case FilterType.Username:
			value = typeof(UsernameCredentialFilter);
			break;
		case FilterType.UserProfile:
			value = typeof(UserProfileFilter);
			break;
		case FilterType.Wildcard:
			value = typeof(WildcardFilter);
			break;
		case FilterType.Input:
			value = typeof(InputFilter);
			break;
		case FilterType.InputOutput:
			value = typeof(InputOutputFilter);
			break;
		case FilterType.Output:
			value = typeof(OutputFilter);
			break;
		case FilterType.BatchingTermination:
			value = typeof(BatchingTerminationFilter);
			break;
		case FilterType.Batching:
			value = typeof(BatchingFilter);
			break;
		case FilterType.Timestamp:
			value = typeof(TimestampFilter);
			break;
		case FilterType.UserCulture:
			value = typeof(UserCultureFilter);
			break;
		case FilterType.ActivityId:
			value = typeof(ActivityIdFilter);
			break;
		case FilterType.Sorting:
			value = typeof(SortingFilter);
			break;
		}
		filterImplTypeField.SetValue(mo, value);
		ULS.SendTraceTag(962998892u, ULSCat.msoulscat_SPS_BusinessData, ULSTraceLevel.Verbose, "Materialized FilterDescriptor fields");
	}
}
