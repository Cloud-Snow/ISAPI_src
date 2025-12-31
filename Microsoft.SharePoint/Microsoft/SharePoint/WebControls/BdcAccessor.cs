using System;
using System.Collections.Generic;
using System.Globalization;
using System.Security.Permissions;
using Microsoft.BusinessData.Infrastructure;
using Microsoft.BusinessData.MetadataModel;
using Microsoft.BusinessData.MetadataModel.Collections;
using Microsoft.SharePoint.Diagnostics;
using Microsoft.SharePoint.Security;

namespace Microsoft.SharePoint.WebControls;

[SharePointPermission(SecurityAction.InheritanceDemand, ObjectModel = true)]
[SharePointPermission(SecurityAction.LinkDemand, ObjectModel = true)]
public class BdcAccessor
{
	public delegate bool Validator(IMetadataObject metadataObject);

	internal class LobSystemInstanceEntityPairComparator : IComparer<Pair<ILobSystemInstance, IEntity>>
	{
		public int Compare(Pair<ILobSystemInstance, IEntity> pair1, Pair<ILobSystemInstance, IEntity> pair2)
		{
			string strA = pair1.First.GetDefaultDisplayName() + pair1.Second.GetDefaultDisplayName();
			string strB = pair2.First.GetDefaultDisplayName() + pair2.Second.GetDefaultDisplayName();
			return string.Compare(strA, strB, StringComparison.CurrentCulture);
		}
	}

	internal static class BdcAccessorMatchValidators
	{
		public static bool ValidateEntitySecurity(IMetadataObject metadataObject)
		{
			if (!(metadataObject is IEntity entity))
			{
				return true;
			}
			bool flag = entity.GetAccessControlList().AccessCheck(BdcRights.SelectableInClients);
			if (!flag)
			{
				ULS.SendTraceTag(1681157686u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.High, "ValidateEntitySecurity failed for entity: " + entity.Name);
			}
			return flag;
		}

		public static bool ValidateFindSpecificExistence(IMetadataObject metadataObject)
		{
			if (!(metadataObject is IEntity entity))
			{
				return true;
			}
			bool flag = entity.GetMethodInstances(MethodInstanceType.SpecificFinder).Count > 0;
			if (!flag)
			{
				ULS.SendTraceTag(1681157687u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.High, "ValidateFindSpecificExistence failed for entity: " + entity.Name);
			}
			return flag;
		}

		public static bool ValidateFinderExistence(IMetadataObject metadataObject)
		{
			bool flag = false;
			if (!(metadataObject is IEntity entity))
			{
				return true;
			}
			flag = entity.GetMethodInstances(MethodInstanceType.Finder).Count > 0;
			if (!flag)
			{
				ULS.SendTraceTag(1714974563u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.High, "ValidateFinderExistence failed for entity: " + entity.Name);
			}
			return flag;
		}

		public static bool ValidateFindSpecificOrFindFilteredExistence(IMetadataObject metadataObject)
		{
			bool flag = false;
			if (!(metadataObject is IEntity entity))
			{
				return true;
			}
			flag = entity.GetMethodInstances(MethodInstanceType.SpecificFinder).Count > 0 || entity.GetMethodInstances(MethodInstanceType.Finder).Count > 0;
			if (!flag)
			{
				ULS.SendTraceTag(1714974564u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.High, "ValidateFindSpecificOrFindFilteredExistence failed for entity: " + entity.Name);
			}
			return flag;
		}

		public static bool ValidateDestinationAssociationExistence(IMetadataObject metadataObject)
		{
			bool flag = false;
			if (!(metadataObject is IEntity entity))
			{
				return true;
			}
			flag = entity.GetDestinationAssociations().Count != 0;
			if (!flag)
			{
				ULS.SendTraceTag(1714974565u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.High, "ValidateDestinationAssociationExistence failed for entity: " + entity.Name);
			}
			return flag;
		}

		public static bool ValidateSingleIdentifierExistence(IMetadataObject metadataObject)
		{
			bool flag = false;
			if (!(metadataObject is IEntity entity))
			{
				return true;
			}
			flag = entity.GetIdentifierCount() == 1;
			if (!flag)
			{
				ULS.SendTraceTag(1714974566u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.High, "ValidateSingleIdentifierExistence failed for entity: " + entity.Name);
			}
			return flag;
		}

		public static bool ValidateDefaultFindSpecificWithFinderExistence(IMetadataObject metadataObject)
		{
			bool flag = false;
			if (!(metadataObject is IEntity entity))
			{
				return true;
			}
			if (entity.GetMethodInstances(MethodInstanceType.SpecificFinder).Count != 0)
			{
				IView defaultSpecificFinderView = entity.GetDefaultSpecificFinderView();
				foreach (IMethodInstance value in entity.GetMethodInstances(MethodInstanceType.Finder).Values)
				{
					IView finderView = entity.GetFinderView(value.Name);
					if (SPExternalList.MethodInViewGroup(entity, value, finderView, defaultSpecificFinderView) && SPExternalList.FinderHasSimpleFilters(value))
					{
						flag = true;
						break;
					}
				}
			}
			if (!flag)
			{
				ULS.SendTraceTag(1714974567u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.High, "ValidateDefaultFindSpecificWithFinderExistence failed for entity: " + entity.Name);
			}
			return flag;
		}
	}

	private IList<Validator> validators = new List<Validator>();

	private uint matchLimit = 100u;

	public uint MatchLimit
	{
		get
		{
			return matchLimit;
		}
		set
		{
			matchLimit = value;
		}
	}

	public BdcAccessor(uint matchLimit)
	{
		if (matchLimit != 0)
		{
			this.matchLimit = matchLimit;
		}
	}

	public void AddMatchValidator(Validator validator)
	{
		if (validator == null)
		{
			throw new ArgumentNullException("validator");
		}
		if (!validators.Contains(validator))
		{
			validators.Add(validator);
		}
	}

	internal IList<Pair<ILobSystemInstance, IEntity>> FindMatching(string lobSystemOrEntityNameFragment, out bool matchLimitExceeded)
	{
		bool matchLimitExceeded2 = false;
		List<Pair<ILobSystemInstance, IEntity>> list = new List<Pair<ILobSystemInstance, IEntity>>(Convert.ToInt32(MatchLimit));
		Dictionary<IEntity, bool> validated = new Dictionary<IEntity, bool>();
		for (int i = 0; i < 2; i++)
		{
			try
			{
				foreach (ILobSystem value in BdcClientUtil.MetadataCatalog.GetLobSystems("*").Values)
				{
					INamedLobSystemInstanceDictionary lobSystemInstances = value.GetLobSystemInstances();
					foreach (ILobSystemInstance value2 in lobSystemInstances.Values)
					{
						string defaultDisplayName = value2.GetDefaultDisplayName();
						string text = (value2.ContainsLocalizedDisplayName() ? value2.GetLocalizedDisplayName() : null);
						if (-1 != defaultDisplayName.IndexOf(lobSystemOrEntityNameFragment, StringComparison.CurrentCultureIgnoreCase) || (text != null && -1 != text.IndexOf(lobSystemOrEntityNameFragment, StringComparison.CurrentCultureIgnoreCase)))
						{
							FillMatchingEntitiesForSystemInstance(string.Empty, value2, list, validated, out matchLimitExceeded2);
						}
						else
						{
							FillMatchingEntitiesForSystemInstance(lobSystemOrEntityNameFragment, value2, list, validated, out matchLimitExceeded2);
						}
						if (matchLimitExceeded2)
						{
							break;
						}
					}
					if (matchLimitExceeded2)
					{
						break;
					}
				}
			}
			catch (MetadataObjectNotFoundException ex)
			{
				ULS.SendTraceTag(892498030u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Monitorable, "EntityPicker got: " + ex.Message + ". This may be ok, but only once.");
				continue;
			}
			break;
		}
		list.Sort(new LobSystemInstanceEntityPairComparator());
		matchLimitExceeded = matchLimitExceeded2;
		return list;
	}

	private void FillMatchingEntitiesForSystemInstance(string entityNameFragment, ILobSystemInstance lobSystemInstance, IList<Pair<ILobSystemInstance, IEntity>> matchingEntities, Dictionary<IEntity, bool> validated, out bool matchLimitExceeded)
	{
		matchLimitExceeded = false;
		foreach (INamedEntityDictionary value2 in lobSystemInstance.GetEntities().Values)
		{
			if (value2.Count == 0)
			{
				ULS.SendTraceTag(1681157685u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Medium, "There are no entities available for LOB System Instance: " + lobSystemInstance.Name);
			}
			foreach (IEntity value3 in value2.Values)
			{
				string defaultDisplayName = value3.GetDefaultDisplayName();
				string text = (value3.ContainsLocalizedDisplayName() ? value3.GetLocalizedDisplayName() : null);
				string text2 = string.Format(CultureInfo.CurrentCulture, SPResource.GetString("BusinessDataFieldEditor_EntityAndSystemFormatString_Text"), new object[2]
				{
					BdcClientUtil.GetLocalizedName(value3),
					BdcClientUtil.GetLocalizedName(lobSystemInstance)
				});
				if (-1 == defaultDisplayName.IndexOf(entityNameFragment, StringComparison.CurrentCultureIgnoreCase) && (text == null || -1 == text.IndexOf(entityNameFragment, StringComparison.CurrentCultureIgnoreCase)) && -1 == text2.IndexOf(entityNameFragment, StringComparison.CurrentCultureIgnoreCase))
				{
					continue;
				}
				bool value = true;
				if (!validated.TryGetValue(value3, out value))
				{
					value = true;
					try
					{
						foreach (Validator validator in validators)
						{
							value &= validator(value3);
						}
					}
					catch (Exception ex)
					{
						ULS.SendTraceTag(1647540075u, ULSCat.msoulscat_WSS_WebControls, ULSTraceLevel.Medium, "Entity validation failed.  Error: " + ex.ToString());
						value = false;
					}
					validated[value3] = value;
				}
				if (value)
				{
					if (matchingEntities.Count >= MatchLimit)
					{
						matchLimitExceeded = true;
						break;
					}
					matchingEntities.Add(new Pair<ILobSystemInstance, IEntity>(lobSystemInstance, value3));
				}
			}
			if (matchLimitExceeded)
			{
				break;
			}
		}
	}
}
