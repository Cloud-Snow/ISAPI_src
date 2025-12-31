using System;
using System.Collections.Generic;

namespace Microsoft.Office.Server.Search.DelveApi.DataAccess.AvailabilityCheck;

internal static class DelveSkuConstants
{
	public const string CapabilityStatus = "enabled";

	public static readonly Dictionary<Guid, string> DelveEnabledSkus = new Dictionary<Guid, string>
	{
		{
			new Guid("5efa2fc4-e7b9-4b01-aff8-bb6c03357173"),
			"ACADEMYPACK_B_PILOT"
		},
		{
			new Guid("99d3b53b-4314-49da-aabc-4f4a7c047cac"),
			"ACADEMYPACK_PILOT"
		},
		{
			new Guid("189a915c-fe4f-4ffa-bde4-85b9628d07a0"),
			"DEVELOPERPACK"
		},
		{
			new Guid("38d4f532-d151-4dba-a2f8-a896ecf9043f"),
			"DEVELOPERPACK_B_PILOT"
		},
		{
			new Guid("ee810e98-ad50-46e9-b4f2-9ac838989150"),
			"DEVELOPERPACK_GOV"
		},
		{
			new Guid("b5863444-7b6e-4125-82d3-c9940be38219"),
			"DEVELOPERPACK_PILOT"
		},
		{
			new Guid("6fd2c87f-b296-42f0-b197-1e91e994b900"),
			"ENTERPRISEPACK"
		},
		{
			new Guid("2eb4ba84-035b-42d6-8ebb-827c0f09bb72"),
			"ENTERPRISEPACK_B_PILOT"
		},
		{
			new Guid("f5a9147f-b4f8-4924-a9f0-8fadaac4982f"),
			"ENTERPRISEPACK_EDULRG"
		},
		{
			new Guid("e4fa3838-3d01-42df-aa28-5e0a4c68604b"),
			"ENTERPRISEPACK_FACULTY"
		},
		{
			new Guid("535a3a29-c5f0-42fe-8215-d3b9e1f38c4a"),
			"ENTERPRISEPACK_GOV"
		},
		{
			new Guid("ba213450-6e5b-4569-83d3-5b6bd4aa9cd7"),
			"ENTERPRISEPACK_PILOT"
		},
		{
			new Guid("8fc2205d-4e51-4401-97f0-5c89ef1aafbb"),
			"ENTERPRISEPACK_STUDENT"
		},
		{
			new Guid("074d176f-8bae-4128-9225-6a4d0bb7430f"),
			"ENTERPRISEPACKLRG"
		},
		{
			new Guid("1908916a-464c-44c1-8f86-55f260ed9643"),
			"ENTERPRISEPACKWITHOUTPROPLUS"
		},
		{
			new Guid("24aebea8-7fac-48d0-8750-de4ee1fde205"),
			"ENTERPRISEPACKWITHOUTPROPLUS_GOV"
		},
		{
			new Guid("1392051d-0cb9-4b7a-88d5-621fee5e8711"),
			"ENTERPRISEWITHSCAL"
		},
		{
			new Guid("16732e85-c0e3-438e-a82f-71f39cbe2acb"),
			"ENTERPRISEWITHSCAL_FACULTY"
		},
		{
			new Guid("06c4934b-b369-4009-b113-aa3aaa1995e6"),
			"ENTERPRISEWITHSCAL_GOV"
		},
		{
			new Guid("05e8cabf-68b5-480f-a930-2143d472d959"),
			"ENTERPRISEWITHSCAL_STUDENT"
		},
		{
			new Guid("24fd7e37-3c0c-409b-a5c6-8dce944c6ced"),
			"ENTERPRISEWITHSCAL_VOICECONF"
		},
		{
			new Guid("b865e169-24fb-4d7c-926e-c557a48080b6"),
			"ENTERPRISEWITHSCALWITHOUTPROPLUS"
		},
		{
			new Guid("cc2caa35-67d8-4f58-ad98-5c032df0f4ba"),
			"ENTERPRISEWITHSCALWITHOUTPROPLUS_GOV"
		},
		{
			new Guid("04a7fb0d-32e0-4241-b4f5-3f7618cd1162"),
			"MIDSIZEPACK"
		},
		{
			new Guid("9f712121-70a1-4439-953b-4cb08f275f5f"),
			"MIDSIZEPACK_LEGACY"
		},
		{
			new Guid("67194f98-bc21-4890-b4c7-04a594c6b87b"),
			"MIDSIZEPACKWITHEXCHANGEARCHIVE_ADDON"
		},
		{
			new Guid("3b555118-da6a-4418-894f-7df1e2096870"),
			"O365_BUSINESS_ESSENTIALS"
		},
		{
			new Guid("f245ecc8-75af-4f8e-b61f-27d8114de5f3"),
			"O365_BUSINESS_PREMIUM"
		},
		{
			new Guid("ac5cef5d-921b-4f97-9ef3-c99076e5470f"),
			"SMB_BUSINESS_PREMIUM"
		},
		{
			new Guid("18181a46-0d4e-45cd-891e-60aabd171b4e"),
			"STANDARDPACK"
		},
		{
			new Guid("a19037fc-48b4-4d57-b079-ce44b7832473"),
			"STANDARDPACK_FACULTY"
		},
		{
			new Guid("3f4babde-90ec-47c6-995d-d223749065d1"),
			"STANDARDPACK_GOV"
		},
		{
			new Guid("d37ba356-38c5-4c82-90da-3d714f72a382"),
			"STANDARDPACK_STUDENT"
		},
		{
			new Guid("6e8353b7-3362-4039-a52f-d57677ca187f"),
			"STANDARDPACKWITHEXCHANGEARCHIVE_ADDON"
		},
		{
			new Guid("6634e0ce-1a9f-428c-a498-f84ec7b8aa2e"),
			"STANDARDWOFFPACK"
		},
		{
			new Guid("94763226-9b3c-4e75-a931-5c89701abe66"),
			"STANDARDWOFFPACK_FACULTY"
		},
		{
			new Guid("4c56dad4-97cb-4174-ab07-78e0275df6da"),
			"STANDARDWOFFPACK_GOV"
		},
		{
			new Guid("78e66a63-337a-4a9a-8959-41c6654dfb56"),
			"STANDARDWOFFPACK_IW_FACULTY"
		},
		{
			new Guid("e82ae690-a2d5-4d76-8d30-7c6e01e6022e"),
			"STANDARDWOFFPACK_IW_STUDENT"
		},
		{
			new Guid("314c4481-f395-4525-be8b-2ec4bb1e9d91"),
			"STANDARDWOFFPACK_STUDENT"
		}
	};

	public static readonly Dictionary<Guid, string> SharePointServicePlans = new Dictionary<Guid, string>
	{
		{
			new Guid("a361d6e2-509e-4e25-a8ad-950060064ef4"),
			"SHAREPOINT_S_DEVELOPER"
		},
		{
			new Guid("828c2b6a-bf85-4103-bbc7-d22d36d7dec5"),
			"SHAREPOINT_S_DEVELOPER_B_PILOT"
		},
		{
			new Guid("6c1e1afb-e231-4bff-abf2-5c93e271f694"),
			"SHAREPOINT_S_DEVELOPER_GOV"
		},
		{
			new Guid("6bfc447a-7497-43af-9561-3ee81260e2b1"),
			"SHAREPOINT_S_DEVELOPER_PILOT"
		},
		{
			new Guid("32c173cd-bbde-4b64-a45c-6234f756e1b2"),
			"SHAREPOINT_S_ENTERPRISE_B_PILOT"
		},
		{
			new Guid("ae978e94-23ef-4c3b-8cd0-ba576f9c455c"),
			"SHAREPOINT_S_ENTERPRISE_PILOT"
		},
		{
			new Guid("5dbe027f-2339-4123-9542-606e4d348a72"),
			"SHAREPOINTENTERPRISE"
		},
		{
			new Guid("63038b2c-28d0-45f6-bc36-33062963b498"),
			"SHAREPOINTENTERPRISE_EDU"
		},
		{
			new Guid("3f804828-b016-40cd-be71-fb1368e8dcbb"),
			"SHAREPOINTENTERPRISE_EDULRG"
		},
		{
			new Guid("153f85dd-d912-4762-af6c-d6e0fb4f6692"),
			"SHAREPOINTENTERPRISE_GOV"
		},
		{
			new Guid("6b5b6a67-fc72-4a1f-a2b5-beecf05de761"),
			"SHAREPOINTENTERPRISE_MIDMARKET"
		},
		{
			new Guid("6fc31d91-cb7f-45ad-885a-bb357a2c98b5"),
			"SHAREPOINTENTERPRISELRG"
		},
		{
			new Guid("c7699d2e-19aa-44de-8edf-1736da088ca1"),
			"SHAREPOINTSTANDARD"
		},
		{
			new Guid("0a4983bb-d3e5-4a09-95d8-b2d0127b3df5"),
			"SHAREPOINTSTANDARD_EDU"
		},
		{
			new Guid("5dba4eee-6994-480c-88d5-44c9c1de647e"),
			"SHAREPOINTSTANDARD_EDU_B_PILOT"
		},
		{
			new Guid("639e4bc2-37bc-4ec9-8e4a-280d9dbf8649"),
			"SHAREPOINTSTANDARD_EDU_PILOT"
		},
		{
			new Guid("f9c43823-deb4-46a8-aa65-8b551f0c4f8a"),
			"SHAREPOINTSTANDARD_GOV"
		}
	};
}
