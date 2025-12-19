using Microsoft.Crm.Sdk.Messages;
using Microsoft.PowerPlatform.Dataverse.Client;
using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Query;
using System;
using System.Collections.Generic;
using System.Linq;
using System.Text;
using System.Threading.Tasks;

namespace Arvato.Migration.Tools
{
    public class AED
    {
        public void DeleteCallbackRegs()
        {
            IOrganizationService service = CreateCrmService();

            var qe = new QueryExpression("callbackregistration")
            {
                ColumnSet = new ColumnSet("callbackregistrationid", "name", "filterexpression", "createdon"),
                Criteria =
            {
                Filters =
                {
                    new FilterExpression(LogicalOperator.And)
                    {
                        // Example: most flow webhooks point to logic.azure.com
                        Conditions =
                        {
                            new ConditionExpression("filterexpression", ConditionOperator.BeginsWith, "(startswith")
                            // OR: new ConditionExpression("name", ConditionOperator.Equal, "<your-name>")
                            // OR: new ConditionExpression("callbackregistrationid", ConditionOperator.Equal, "<guid>")
                        }
                    }
                }
            }
            };

            var results = service.RetrieveMultiple(qe);

            foreach (Entity entity in results.Entities)
            {
                try
                {
                    service.Delete(entity.LogicalName, entity.Id);
                }

                catch (Exception ex)
                {
                    Console.WriteLine($"Error deleting record {entity.Id}: {ex.Message}");
                }
            }


        }

        public void RenameArvatoWorkflows()
        {
            IOrganizationService service = CreateCrmService();

            var qe = new QueryExpression("workflow")
            {
                ColumnSet = new ColumnSet("workflowid", "name", "statecode", "statuscode"),
                Criteria =
                {
                    Filters =
                    {
                        new FilterExpression(LogicalOperator.And)
                        {
                            Conditions =
                            {
                                new ConditionExpression("name", ConditionOperator.Like, "%Arvato%")
                            }
                        }
                    }
                }
            };

            var results = service.RetrieveMultiple(qe);

            Console.WriteLine($"Found {results.Entities.Count} workflows beginning with '[Arvato]'");

            foreach (Entity workflow in results.Entities)
            {
                try
                {
                    string currentName = workflow.GetAttributeValue<string>("name");
                    string newName = currentName.Replace("[Arvato]", "[AEP]");

                    // Create entity to update
                    Entity updateEntity = new Entity("workflow")
                    {
                        Id = workflow.Id
                    };
                    updateEntity["name"] = newName;

                    // Update the workflow
                    service.Update(updateEntity);

                    Console.WriteLine($"Successfully renamed workflow from '{currentName}' to '{newName}'");
                }
                catch (Exception ex)
                {
                    string workflowName = workflow.GetAttributeValue<string>("name");
                    Console.WriteLine($"Error updating workflow '{workflowName}' (ID: {workflow.Id}): {ex.Message}");
                }
            }

            Console.WriteLine("Workflow renaming process completed.");
        }

        public void ListAllComponentsInSolution(string solutionUniqueName = "AEPEnergySuiteNTSsuiteIntegrationCustomerService")
        {
            IOrganizationService service = CreateCrmService();

            Console.WriteLine($"Retrieving all components in solution '{solutionUniqueName}'...\n");

            // 1) Get solution
            var solutionQuery = new QueryExpression("solution")
            {
                ColumnSet = new ColumnSet("solutionid", "uniquename", "friendlyname", "version", "publisherid"),
                Criteria = new FilterExpression(LogicalOperator.And)
                {
                    Conditions =
            {
                new ConditionExpression("uniquename", ConditionOperator.Equal, solutionUniqueName)
            }
                }
            };

            var solutionResults = service.RetrieveMultiple(solutionQuery);
            if (solutionResults.Entities.Count == 0)
            {
                Console.WriteLine($"Solution '{solutionUniqueName}' not found.");
                return;
            }

            var solution = solutionResults.Entities[0];
            var solutionId = solution.Id;
            var friendlyName = solution.GetAttributeValue<string>("friendlyname");
            var version = solution.GetAttributeValue<string>("version");

            Console.WriteLine("=== SOLUTION INFORMATION ===");
            Console.WriteLine($"Display Name : {friendlyName}");
            Console.WriteLine($"Unique Name  : {solutionUniqueName}");
            Console.WriteLine($"Version      : {version}");
            Console.WriteLine($"Solution ID  : {solutionId}\n");

            // 2) Get ALL solution components (paged)
            var componentQuery = new QueryExpression("solutioncomponent")
            {
                ColumnSet = new ColumnSet("objectid", "componenttype", "rootcomponentbehavior"),
                Criteria = new FilterExpression(LogicalOperator.And)
                {
                    Conditions =
            {
                new ConditionExpression("solutionid", ConditionOperator.Equal, solutionId)
            }
                },
                PageInfo = new PagingInfo { Count = 5000, PageNumber = 1 }
            };

            var allComponents = new List<Entity>();
            while (true)
            {
                var page = service.RetrieveMultiple(componentQuery);
                allComponents.AddRange(page.Entities);

                if (!page.MoreRecords) break;

                componentQuery.PageInfo.PageNumber++;
                componentQuery.PageInfo.PagingCookie = page.PagingCookie;
            }

            Console.WriteLine($"Total components in solution: {allComponents.Count}\n");

            // 3) Known component type labels (leave numeric values as-is; we’ll also detect App Actions by lookup)
            var componentTypes = new Dictionary<int, string>
    {
        { 1, "Entity (Table Metadata)" },
        { 2, "Attribute (Column Metadata)" },
        { 3, "Relationship (Metadata)" },
        { 9, "Global Option Set (Metadata)" },
        { 24, "Form" },
        { 26, "Saved Query (View)" },
        { 29, "Workflow/Process" },
        { 31, "Report" },
        { 36, "Email Template" },
        { 60, "System Form" },
        { 61, "Web Resource" },
        { 62, "Site Map" },
        { 90, "Plugin Type" },
        { 91, "Plugin Assembly" },
        { 92, "SDK Message Processing Step" },
        { 95, "Service Endpoint" },
        { 300, "Canvas App" },
        { 371, "Connector" },
        { 372, "Environment Variable Definition" },
        { 373, "Environment Variable Value" }, // sometimes appears as 380 depending on org build
        { 380, "Environment Variable Value" }
    };

            // 4) Build a set of all object IDs to intersect with tables we care about (App Action, etc.)
            var allObjectIds = new HashSet<Guid>(
                allComponents.Select(c => c.GetAttributeValue<Guid>("objectid"))
                             .Where(g => g != Guid.Empty));

            // Detect App Actions by querying appaction where id IN solution component objectids
            var appActionIds = new HashSet<Guid>();
            if (allObjectIds.Count > 0)
            {
                // chunk IN() to avoid 2000-parameter limits
                const int chunkSize = 800;
                var ids = allObjectIds.ToList();
                for (int i = 0; i < ids.Count; i += chunkSize)
                {
                    var chunk = ids.Skip(i).Take(chunkSize).ToArray();
                    var appActionQuery = new QueryExpression("appaction")
                    {
                        ColumnSet = new ColumnSet("name"),
                        Criteria = new FilterExpression(LogicalOperator.And)
                        {
                            Conditions =
                    {
                        new ConditionExpression("appactionid", ConditionOperator.In, chunk)
                    }
                        }
                    };

                    var appActionResults = service.RetrieveMultiple(appActionQuery);
                    foreach (var e in appActionResults.Entities)
                        appActionIds.Add(e.Id);
                }
            }

            // 5) Summary by numeric type
            var summary = allComponents
                .GroupBy(c => c.GetAttributeValue<OptionSetValue>("componenttype")?.Value ?? 0)
                .OrderBy(g => g.Key)
                .Select(g => new
                {
                    Type = g.Key,
                    TypeName = componentTypes.TryGetValue(g.Key, out var n) ? n : $"Unknown Type ({g.Key})",
                    Count = g.Count()
                })
                .ToList();

            Console.WriteLine("=== COMPONENT SUMMARY BY TYPE ===");
            foreach (var row in summary)
                Console.WriteLine($"{row.TypeName}: {row.Count}");

            // 6) Full listing with App Action labeling
            Console.WriteLine("\n=== COMPLETE COMPONENT LIST ===");
            Console.WriteLine("Note: Metadata-backed items (tables/columns/relationships/global option sets) don't have names resolved here.\n");

            foreach (var comp in allComponents
                     .OrderBy(c => c.GetAttributeValue<OptionSetValue>("componenttype")?.Value ?? 0)
                     .ThenBy(c => c.GetAttributeValue<Guid>("objectid")))
            {
                var type = comp.GetAttributeValue<OptionSetValue>("componenttype")?.Value ?? 0;
                var objectId = comp.GetAttributeValue<Guid>("objectid");

                // Prefer explicit App Action label when detected
                var baseTypeName = componentTypes.TryGetValue(type, out var tn) ? tn : $"Unknown Type ({type})";
                var typeName = appActionIds.Contains(objectId) ? "App Action" : baseTypeName;

                var behavior = comp.Contains("rootcomponentbehavior")
                    ? comp.GetAttributeValue<OptionSetValue>("rootcomponentbehavior")?.Value.ToString()
                    : "N/A";

                Console.WriteLine($"• {typeName}");
                Console.WriteLine($"  ObjectId               : {objectId}");
                Console.WriteLine($"  ComponentType (int)    : {type}");
                Console.WriteLine($"  RootComponentBehavior  : {behavior}");
            }

            Console.WriteLine("\n=== COMPONENT LISTING COMPLETED ===");
        }


        public void RemoveAppActionsFromSolution(string solutionUniqueName = "AEPEnergySuiteNTSsuiteIntegrationCustomerService")
        {
            IOrganizationService service = CreateCrmService();

            Console.WriteLine($"Scanning solution '{solutionUniqueName}' for App Actions...");

            // 1) Get the solution
            var sol = service.RetrieveMultiple(new QueryExpression("solution")
            {
                ColumnSet = new ColumnSet("solutionid", "friendlyname", "ismanaged"),
                Criteria = new FilterExpression
                {
                    Conditions =
            {
                new ConditionExpression("uniquename", ConditionOperator.Equal, solutionUniqueName)
            }
                }
            }).Entities.FirstOrDefault();

            if (sol == null)
            {
                Console.WriteLine($"Solution '{solutionUniqueName}' not found.");
                return;
            }

            if (sol.GetAttributeValue<bool?>("ismanaged") == true)
            {
                Console.WriteLine("This is a MANAGED solution. You cannot remove components from a managed solution.");
                return;
            }

            var solutionId = sol.Id;
            Console.WriteLine($"Found solution '{sol.GetAttributeValue<string>("friendlyname")}' ({solutionId}).");

            // 2) Pull ALL solution components (paged)
            var allComponents = new List<Entity>();
            var q = new QueryExpression("solutioncomponent")
            {
                ColumnSet = new ColumnSet("objectid", "componenttype"),
                Criteria = new FilterExpression
                {
                    Conditions =
            {
                new ConditionExpression("solutionid", ConditionOperator.Equal, solutionId)
            }
                },
                PageInfo = new PagingInfo { Count = 5000, PageNumber = 1 }
            };

            while (true)
            {
                var page = service.RetrieveMultiple(q);
                allComponents.AddRange(page.Entities);

                if (!page.MoreRecords) break;
                q.PageInfo.PageNumber++;
                q.PageInfo.PagingCookie = page.PagingCookie;
            }

            if (allComponents.Count == 0)
            {
                Console.WriteLine("No components found in this solution.");
                return;
            }

            // 3) Detect App Actions by intersecting objectids with appaction table
            var allObjectIds = allComponents
                .Select(c => c.GetAttributeValue<Guid>("objectid"))
                .Where(id => id != Guid.Empty)
                .Distinct()
                .ToList();

            var appActionIds = new HashSet<Guid>();
            var appActionNames = new Dictionary<Guid, string>();

            const int chunkSize = 800;
            for (int i = 0; i < allObjectIds.Count; i += chunkSize)
            {
                var chunk = allObjectIds.Skip(i).Take(chunkSize).ToArray();

                var appActionQuery = new QueryExpression("appaction")
                {
                    ColumnSet = new ColumnSet("name"),
                    Criteria = new FilterExpression
                    {
                        Conditions =
                {
                    new ConditionExpression("appactionid", ConditionOperator.In, chunk)
                }
                    }
                };

                var appActionResults = service.RetrieveMultiple(appActionQuery);
                foreach (var e in appActionResults.Entities)
                {
                    appActionIds.Add(e.Id);
                    appActionNames[e.Id] = e.GetAttributeValue<string>("name") ?? string.Empty;
                }
            }

            var appActionComponents = allComponents
                .Where(c => appActionIds.Contains(c.GetAttributeValue<Guid>("objectid")))
                .ToList();

            Console.WriteLine($"Found {appActionComponents.Count} App Action component(s) to remove.");

            if (appActionComponents.Count == 0)
            {
                Console.WriteLine("Nothing to remove.");
                return;
            }

            // 4) (Optional) dependency check before removal
            bool checkDependencies = true;

            int removed = 0, skipped = 0, failed = 0;

            foreach (var comp in appActionComponents)
            {
                var objId = comp.GetAttributeValue<Guid>("objectid");
                var compType = comp.GetAttributeValue<OptionSetValue>("componenttype")?.Value
                                ?? throw new InvalidPluginExecutionException("ComponentType missing on solutioncomponent row.");

                var display = appActionNames.TryGetValue(objId, out var nm) && !string.IsNullOrWhiteSpace(nm)
                    ? nm
                    : objId.ToString();

                try
                {
                    // Check dependencies (best practice when removing from a solution)
                    if (checkDependencies)
                    {
                        var depReq = new RetrieveDependenciesForDeleteRequest
                        {
                            ComponentType = compType,
                            ObjectId = objId
                        };
                        var depRes = (RetrieveDependenciesForDeleteResponse)service.Execute(depReq);
                        if (depRes.EntityCollection?.Entities?.Count > 0)
                        {
                            skipped++;
                            Console.WriteLine($"SKIP (has dependencies): App Action '{display}'  [ObjectId={objId}]");
                            continue;
                        }
                    }

                    // 5) Remove from solution (unmanaged)
                    var removeReq = new RemoveSolutionComponentRequest
                    {
                        SolutionUniqueName = solutionUniqueName,
                        ComponentId = objId,
                        ComponentType = compType
                    };

                    //service.Execute(removeReq);
                    //removed++;
                    Console.WriteLine($"Removed: App Action '{display}'  [ObjectId={objId}]");
                }
                catch (Exception ex)
                {
                    failed++;
                    Console.WriteLine($"FAILED: App Action '{display}'  [ObjectId={objId}]  Error: {ex.Message}");
                }
            }

            Console.WriteLine($"\nDone. Removed={removed}, Skipped(dependencies)={skipped}, Failed={failed}");
        }

        static IOrganizationService CreateCrmService()
        {
            try
            {
                string connectionStr = "AuthType=OAuth;" +
                                      "Url=https://aep-energy-suite-dev.crm4.dynamics.com/;" +
                                      "Username=marino.ivakovic@arvatom365.net;" +
                                      "RedirectUri=http://localhost;" +
                                      "RequireNewInstance=true;" +
                                      "LoginPrompt=Auto";

                var serviceClient = new ServiceClient(connectionStr);

                if (serviceClient.IsReady)
                {
                    Console.WriteLine("Connected to CRM successfully!");
                }
                else
                {
                    Console.WriteLine($"Failed to connect to CRM: {serviceClient.LastError}");
                }
                return serviceClient;
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                return null;
            }
        }
    }
}
