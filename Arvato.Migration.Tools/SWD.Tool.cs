using Microsoft.Crm.Sdk.Messages;
using Microsoft.PowerPlatform.Dataverse.Client;
using Microsoft.Xrm.Sdk;
using Microsoft.Xrm.Sdk.Messages;
using Microsoft.Xrm.Sdk.Metadata;
using Microsoft.Xrm.Sdk.Query;
using System;
using System.Collections.Concurrent;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using System.Text;
using System.Text.Json;
using System.Threading.Tasks;
using ClosedXML.Excel;

namespace Arvato.Migration.Tools
{
    public class SWD
    {
        static IOrganizationService CreateCrmService()
        {
            try
            {
                string connectionStr = "AuthType=OAuth;" +
                                      "Url=https://swd-test.crm4.dynamics.com/;" +
                                      "Username=adm-dynamics@stwdinslaken.onmicrosoft.com;" +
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

        public void UpdateContractAccountBusinessUnits()
        {
            var service = CreateCrmService();
            if (service == null)
            {
                Console.WriteLine("Failed to connect to CRM service.");
                return;
            }

            Console.WriteLine($"\n{new string('=', 80)}");
            Console.WriteLine("CONTRACT ACCOUNT BUSINESS UNIT UPDATE");
            Console.WriteLine($"{new string('=', 80)}\n");

            // Load mapping file
            string mappingFilePath = Path.Combine("swd-excel-files", "businessunits_mapping.json");
            if (!File.Exists(mappingFilePath))
            {
                Console.WriteLine($"Mapping file not found: {mappingFilePath}");
                return;
            }

            Dictionary<string, string> opbukMapping;
            try
            {
                string mappingJson = File.ReadAllText(mappingFilePath);
                opbukMapping = JsonSerializer.Deserialize<Dictionary<string, string>>(mappingJson);
                Console.WriteLine($"✓ Loaded mapping file with {opbukMapping.Count} entries\n");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading mapping file: {ex.Message}");
                return;
            }

            // Load Excel file
            string excelFilePath = Path.Combine("swd-excel-files", "Vertragskonten_1000.xlsx");
            if (!File.Exists(excelFilePath))
            {
                Console.WriteLine($"Excel file not found: {excelFilePath}");
                return;
            }

            var excelRecords = new List<ContractAccountExcelRecord>();
            try
            {
                using (var workbook = new XLWorkbook(excelFilePath))
                {
                    var worksheet = workbook.Worksheet(1);
                    var rows = worksheet.RowsUsed().Skip(1); // Skip header

                    foreach (var row in rows) // Process only 50 records
                    {
                        var record = new ContractAccountExcelRecord
                        {
                            VKONT = row.Cell(1).GetValue<string>(),
                            GPART = row.Cell(2).GetValue<string>(),
                            OPBUK = row.Cell(3).GetValue<string>()
                        };
                        excelRecords.Add(record);
                    }
                }
                Console.WriteLine($"✓ Loaded {excelRecords.Count} records from Excel\n");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error loading Excel file: {ex.Message}");
                return;
            }

            // Pre-cache business units to avoid repeated queries
            var businessUnitCache = new ConcurrentDictionary<string, Guid>();
            Console.WriteLine("Pre-loading business units...");
            foreach (var opbuk in opbukMapping.Keys)
            {
                if (!businessUnitCache.ContainsKey(opbuk))
                {
                    string businessUnitName = opbukMapping[opbuk];
                    var businessUnitQuery = new QueryExpression("businessunit")
                    {
                        ColumnSet = new ColumnSet("businessunitid", "name"),
                        Criteria = new FilterExpression
                        {
                            Conditions =
                    {
                        new ConditionExpression("name", ConditionOperator.Equal, businessUnitName)
                    }
                        },
                        TopCount = 1
                    };

                    var businessUnitResults = service.RetrieveMultiple(businessUnitQuery);
                    if (businessUnitResults.Entities.Count > 0)
                    {
                        businessUnitCache[opbuk] = businessUnitResults.Entities[0].Id;
                    }
                }
            }
            Console.WriteLine($"✓ Cached {businessUnitCache.Count} business units\n");

            // Thread-safe counters
            int totalProcessed = 0;
            int successfulUpdates = 0;
            int failedUpdates = 0;
            int notFoundInCrm = 0;
            int notFoundInMapping = 0;
            int businessUnitNotFound = 0;
            object lockObject = new object();

            var updateResults = new ConcurrentBag<ContractAccountUpdateResult>();

            Console.WriteLine($"Processing {excelRecords.Count} records with 6 parallel threads...\n");

            // Process records in parallel using the single service instance
            Parallel.ForEach(excelRecords, new ParallelOptions { MaxDegreeOfParallelism = 6 }, excelRecord =>
            {
                var result = new ContractAccountUpdateResult
                {
                    VKONT = excelRecord.VKONT,
                    OPBUK = excelRecord.OPBUK
                };

                try
                {
                    // Check if OPBUK exists in mapping
                    if (!opbukMapping.ContainsKey(excelRecord.OPBUK))
                    {
                        result.Status = "MappingNotFound";
                        result.ErrorMessage = $"OPBUK '{excelRecord.OPBUK}' not found in mapping";

                        lock (lockObject)
                        {
                            totalProcessed++;
                            notFoundInMapping++;
                            Console.Write($"\r[{totalProcessed}/{excelRecords.Count}] Success: {successfulUpdates} | Failed: {failedUpdates} | Not Found: {notFoundInCrm} | No Mapping: {notFoundInMapping} | BU Not Found: {businessUnitNotFound}");
                        }

                        updateResults.Add(result);
                        return;
                    }

                    string businessUnitName = opbukMapping[excelRecord.OPBUK];
                    result.BusinessUnitName = businessUnitName;

                    // Get business unit from cache
                    if (!businessUnitCache.TryGetValue(excelRecord.OPBUK, out Guid businessUnitId))
                    {
                        result.Status = "BusinessUnitNotFound";
                        result.ErrorMessage = $"Business unit '{businessUnitName}' not found in CRM";

                        lock (lockObject)
                        {
                            totalProcessed++;
                            businessUnitNotFound++;
                            Console.Write($"\r[{totalProcessed}/{excelRecords.Count}] Success: {successfulUpdates} | Failed: {failedUpdates} | Not Found: {notFoundInCrm} | No Mapping: {notFoundInMapping} | BU Not Found: {businessUnitNotFound}");
                        }

                        updateResults.Add(result);
                        return;
                    }

                    result.BusinessUnitId = businessUnitId.ToString();

                    // Find contract account by VKONT
                    var contractAccountQuery = new QueryExpression("arvato_contractaccount")
                    {
                        ColumnSet = new ColumnSet("arvato_contractaccountid", "arvato_externalcontractaccountnumber", "owningbusinessunit"),
                        Criteria = new FilterExpression
                        {
                            Conditions =
                    {
                        new ConditionExpression("arvato_externalcontractaccountnumber", ConditionOperator.Equal, excelRecord.VKONT)
                    }
                        },
                        TopCount = 1
                    };

                    var contractAccountResults = service.RetrieveMultiple(contractAccountQuery);
                    if (contractAccountResults.Entities.Count == 0)
                    {
                        result.Status = "ContractAccountNotFound";
                        result.ErrorMessage = $"Contract account with VKONT '{excelRecord.VKONT}' not found";

                        lock (lockObject)
                        {
                            totalProcessed++;
                            notFoundInCrm++;
                            Console.Write($"\r[{totalProcessed}/{excelRecords.Count}] Success: {successfulUpdates} | Failed: {failedUpdates} | Not Found: {notFoundInCrm} | No Mapping: {notFoundInMapping} | BU Not Found: {businessUnitNotFound}");
                        }

                        updateResults.Add(result);
                        return;
                    }

                    var contractAccount = contractAccountResults.Entities[0];
                    result.ContractAccountId = contractAccount.Id.ToString();

                    // Get current business unit
                    var currentBusinessUnit = contractAccount.GetAttributeValue<EntityReference>("owningbusinessunit");
                    result.OldBusinessUnitId = currentBusinessUnit?.Id.ToString();

                    // Update business unit
                    var updateEntity = new Entity("arvato_contractaccount")
                    {
                        Id = contractAccount.Id
                    };
                    updateEntity["owningbusinessunit"] = new EntityReference("businessunit", businessUnitId);

                    service.Update(updateEntity);

                    result.Status = "Updated";

                    lock (lockObject)
                    {
                        totalProcessed++;
                        successfulUpdates++;
                        Console.Write($"\r[{totalProcessed}/{excelRecords.Count}] Success: {successfulUpdates} | Failed: {failedUpdates} | Not Found: {notFoundInCrm} | No Mapping: {notFoundInMapping} | BU Not Found: {businessUnitNotFound}");
                    }

                    updateResults.Add(result);
                }
                catch (Exception ex)
                {
                    result.Status = "Failed";
                    result.ErrorMessage = ex.Message;

                    lock (lockObject)
                    {
                        totalProcessed++;
                        failedUpdates++;
                        Console.Write($"\r[{totalProcessed}/{excelRecords.Count}] Success: {successfulUpdates} | Failed: {failedUpdates} | Not Found: {notFoundInCrm} | No Mapping: {notFoundInMapping} | BU Not Found: {businessUnitNotFound}");
                    }

                    updateResults.Add(result);
                }
            });

            Console.WriteLine("\n");

            // Write results to JSON
            string outputPath = Path.Combine(Directory.GetCurrentDirectory(), $"contract_account_bu_update_{DateTime.Now:yyyyMMdd_HHmmss}.json");
            var jsonOptions = new JsonSerializerOptions
            {
                WriteIndented = true,
                Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping
            };

            var report = new
            {
                GeneratedAt = DateTime.Now,
                Summary = new
                {
                    TotalProcessed = totalProcessed,
                    SuccessfulUpdates = successfulUpdates,
                    FailedUpdates = failedUpdates,
                    ContractAccountNotFound = notFoundInCrm,
                    MappingNotFound = notFoundInMapping,
                    BusinessUnitNotFound = businessUnitNotFound
                },
                DetailedResults = updateResults.OrderBy(r => r.VKONT).ToList()
            };

            string jsonOutput = JsonSerializer.Serialize(report, jsonOptions);
            File.WriteAllText(outputPath, jsonOutput, Encoding.UTF8);

            // Console summary
            Console.WriteLine($"{new string('=', 80)}");
            Console.WriteLine("UPDATE SUMMARY");
            Console.WriteLine($"{new string('=', 80)}");
            Console.WriteLine($"Total Processed:              {totalProcessed}");
            Console.WriteLine($"Successfully Updated:         {successfulUpdates}");
            Console.WriteLine($"Failed:                       {failedUpdates}");
            Console.WriteLine($"Contract Account Not Found:   {notFoundInCrm}");
            Console.WriteLine($"Mapping Not Found:            {notFoundInMapping}");
            Console.WriteLine($"Business Unit Not Found:      {businessUnitNotFound}");
            Console.WriteLine($"{new string('=', 80)}");
            Console.WriteLine($"\nReport saved to: {outputPath}\n");
        }

        public async Task CleanFieldsWithLeadingZerosAsync()
        {
            var service = CreateCrmService();
            if (service == null)
            {
                Console.WriteLine("Failed to connect to CRM service.");
                return;
            }

            // Define entities and their fields to check
            var entityFieldMap = new Dictionary<string, string>
            {
                { "arvato_contractaccount", "arvato_externalcontractaccountnumber" },
                { "arvato_pointofconsumption", "arvato_externalpointofconsumptionnumber" },
                { "arvato_contract", "swd_externalkey" },
                { "contact", "arvato_externalcustomernumber" },
                { "account", "arvato_externalcustomernumber" },
                { "arvato_property", "arvato_externalobjectnumber" }
            };

            var cleaningResults = new ConcurrentBag<FieldCleaningRecord>();

            // Process entities in parallel
            var tasks = entityFieldMap.Select(async entityField =>
            {
                string entityName = entityField.Key;
                string fieldName = entityField.Value;

                Console.WriteLine($"Processing {entityName}.{fieldName}...");

                try
                {
                    // Create a separate service connection for each parallel task
                    var taskService = CreateCrmService();
                    if (taskService == null)
                    {
                        Console.WriteLine($"Failed to create service for {entityName}");
                        return;
                    }

                    var records = await Task.Run(() => RetrieveRecordsWithLeadingZeros(taskService, entityName, fieldName));

                    // Process records in parallel using Parallel.ForEach
                    Parallel.ForEach(records, new ParallelOptions { MaxDegreeOfParallelism = 4 }, record =>
                    {
                        var currentValue = record.Contains(fieldName) ? record[fieldName]?.ToString() : null;

                        if (!string.IsNullOrEmpty(currentValue) && currentValue.StartsWith("0"))
                        {
                            var newValue = currentValue.TrimStart('0');

                            // If all zeros, keep at least one zero
                            if (string.IsNullOrEmpty(newValue))
                            {
                                newValue = "0";
                            }

                            cleaningResults.Add(new FieldCleaningRecord
                            {
                                TableName = entityName,
                                FieldName = fieldName,
                                RecordId = record.Id.ToString(),
                                CurrentValue = currentValue,
                                NewValue = newValue
                            });

                            Console.WriteLine($"  Found: {entityName} - {record.Id} - '{currentValue}' -> '{newValue}'");
                        }
                    });

                    Console.WriteLine($"Completed {entityName}.{fieldName} - Found {records.Count} records with leading zeros.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error processing {entityName}.{fieldName}: {ex.Message}");
                }
            });

            await Task.WhenAll(tasks);

            // Write results to JSON file
            string outputPath = Path.Combine(Directory.GetCurrentDirectory(), $"field_cleaning_report_{DateTime.Now:yyyyMMdd_HHmmss}.json");

            var jsonOptions = new JsonSerializerOptions
            {
                WriteIndented = true,
                Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping
            };

            string jsonOutput = JsonSerializer.Serialize(cleaningResults.OrderBy(r => r.TableName).ThenBy(r => r.RecordId), jsonOptions);
            await File.WriteAllTextAsync(outputPath, jsonOutput, Encoding.UTF8);

            Console.WriteLine($"\nCleaning report generated: {outputPath}");
            Console.WriteLine($"Total records to be cleaned: {cleaningResults.Count}");
        }

        public void CleanFieldsWithLeadingZeros()
        {
            var service = CreateCrmService();
            if (service == null)
            {
                Console.WriteLine("Failed to connect to CRM service.");
                return;
            }

            // Define entities and their fields to check
            var entityFieldMap = new Dictionary<string, string>
            {
                { "arvato_contractaccount", "arvato_externalcontractaccountnumber" },
                { "arvato_pointofconsumption", "arvato_externalpointofconsumptionnumber" },
                { "arvato_contract", "swd_externalkey" },
                { "contact", "arvato_externalcustomernumber" },
                { "account", "arvato_externalcustomernumber" },
                { "arvato_property", "arvato_externalobjectnumber" }
            };

            var cleaningResults = new List<FieldCleaningRecord>();
            var entityCounters = new Dictionary<string, EntityUpdateCounter>();
            int totalUpdated = 0;
            int totalFailed = 0;
            int overallProcessed = 0;

            foreach (var entityField in entityFieldMap)
            {
                string entityName = entityField.Key;
                string fieldName = entityField.Value;

                Console.WriteLine($"\n{new string('=', 80)}");
                Console.WriteLine($"Processing {entityName}.{fieldName}...");

                // Initialize counter for this entity
                var counter = new EntityUpdateCounter
                {
                    EntityName = entityName,
                    FieldName = fieldName
                };

                try
                {
                    var records = RetrieveRecordsWithLeadingZeros(service, entityName, fieldName);
                    counter.TotalFound = records.Count;

                    Console.WriteLine($"Found {records.Count} records with leading zeros to process.");

                    int processedInEntity = 0;

                    foreach (var record in records)
                    {
                        var currentValue = record.Contains(fieldName) ? record[fieldName]?.ToString() : null;

                        if (!string.IsNullOrEmpty(currentValue) && currentValue.StartsWith("0"))
                        {
                            var newValue = currentValue.TrimStart('0');

                            // If all zeros, keep at least one zero
                            if (string.IsNullOrEmpty(newValue))
                            {
                                newValue = "0";
                            }

                            var cleaningRecord = new FieldCleaningRecord
                            {
                                TableName = entityName,
                                FieldName = fieldName,
                                RecordId = record.Id.ToString(),
                                CurrentValue = currentValue,
                                NewValue = newValue
                            };

                            // Update the record in CRM
                            try
                            {
                                var updateEntity = new Entity(entityName)
                                {
                                    Id = record.Id
                                };
                                updateEntity[fieldName] = newValue;

                                service.Update(updateEntity);

                                cleaningRecord.Status = "Updated";
                                counter.SuccessfulUpdates++;
                                totalUpdated++;
                                processedInEntity++;
                                overallProcessed++;

                                // Update counter on same line
                                Console.Write($"\rUpdated: {processedInEntity}/{records.Count} (Total: {overallProcessed} | Success: {totalUpdated} | Failed: {totalFailed})");
                            }
                            catch (Exception updateEx)
                            {
                                cleaningRecord.Status = "Failed";
                                cleaningRecord.ErrorMessage = updateEx.Message;
                                counter.FailedUpdates++;
                                totalFailed++;
                                processedInEntity++;
                                overallProcessed++;

                                // Update counter on same line
                                Console.Write($"\rUpdated: {processedInEntity}/{records.Count} (Total: {overallProcessed} | Success: {totalUpdated} | Failed: {totalFailed})");
                            }

                            cleaningResults.Add(cleaningRecord);
                        }
                    }

                    Console.WriteLine(); // Move to next line after processing entity
                    entityCounters[entityName] = counter;
                    Console.WriteLine($"Completed - Found: {counter.TotalFound} | Updated: {counter.SuccessfulUpdates} | Failed: {counter.FailedUpdates}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"\nError processing {entityName}.{fieldName}: {ex.Message}");
                }
            }

            // Write results to JSON file
            string outputPath = Path.Combine(Directory.GetCurrentDirectory(), $"field_cleaning_report_{DateTime.Now:yyyyMMdd_HHmmss}.json");

            var jsonOptions = new JsonSerializerOptions
            {
                WriteIndented = true,
                Encoder = System.Text.Encodings.Web.JavaScriptEncoder.UnsafeRelaxedJsonEscaping
            };

            var report = new
            {
                GeneratedAt = DateTime.Now,
                Summary = new
                {
                    TotalRecordsProcessed = cleaningResults.Count,
                    TotalSuccessfulUpdates = totalUpdated,
                    TotalFailedUpdates = totalFailed
                },
                EntityBreakdown = entityCounters.Values.OrderBy(c => c.EntityName).ToList(),
                DetailedRecords = cleaningResults
            };

            string jsonOutput = JsonSerializer.Serialize(report, jsonOptions);
            File.WriteAllText(outputPath, jsonOutput, Encoding.UTF8);

            // Console summary
            Console.WriteLine($"\n{new string('=', 80)}");
            Console.WriteLine("CLEANING SUMMARY");
            Console.WriteLine($"{new string('=', 80)}");
            Console.WriteLine($"\nEntity Breakdown:");
            Console.WriteLine($"{new string('-', 100)}");
            Console.WriteLine($"{"Entity",-35} {"Field",-35} {"Found",10} {"Updated",10} {"Failed",10}");
            Console.WriteLine($"{new string('-', 100)}");

            foreach (var counter in entityCounters.Values.OrderBy(c => c.EntityName))
            {
                Console.WriteLine($"{counter.EntityName,-35} {counter.FieldName,-35} {counter.TotalFound,10} {counter.SuccessfulUpdates,10} {counter.FailedUpdates,10}");
            }

            Console.WriteLine($"{new string('-', 100)}");
            Console.WriteLine($"{"TOTAL",-35} {"",-35} {entityCounters.Values.Sum(c => c.TotalFound),10} {totalUpdated,10} {totalFailed,10}");
            Console.WriteLine($"{new string('-', 100)}");
            Console.WriteLine($"\nReport saved to: {outputPath}");
            Console.WriteLine($"{new string('=', 80)}\n");
        }

        static List<Entity> RetrieveRecordsWithLeadingZeros(IOrganizationService service, string entityName, string fieldName)
        {
            var results = new List<Entity>();
            int pageNumber = 1;
            string pagingCookie = null;

            while (true)
            {
                var query = new QueryExpression(entityName)
                {
                    ColumnSet = new ColumnSet(fieldName),
                    PageInfo = new PagingInfo
                    {
                        Count = 5000,
                        PageNumber = pageNumber,
                        PagingCookie = pagingCookie
                    }
                };

                // Add condition to filter only non-null values
                query.Criteria.AddCondition(fieldName, ConditionOperator.NotNull);

                var response = service.RetrieveMultiple(query);

                // Filter records that start with '0'
                var filteredRecords = response.Entities
                    .Where(e => e.Contains(fieldName) &&
                                e[fieldName] != null &&
                                e[fieldName].ToString().StartsWith("0"))
                    .ToList();

                results.AddRange(filteredRecords);

                if (response.MoreRecords)
                {
                    pageNumber++;
                    pagingCookie = response.PagingCookie;
                }
                else
                {
                    break;
                }
            }

            return results;
        }

        public void CreateFields()
        {
            var service = CreateCrmService(); // Provide your full connection string

            string entityLogicalName = "salesorder"; // Replace with your entity schema name

            for (int i = 5; i <= 5; i++)
            {
                //CreateDecimalField(service, entityLogicalName, $"arvato_liefermenge{i}", "Liefermenge [kWh]", 0, false);
                //CreateDecimalField(service, entityLogicalName, $"arvato_kalkulationspreisap{i}", "Kalkulationspreis AP [ct/kWh]", 3, false);
                //CreateDecimalField(service, entityLogicalName, $"arvato_settlementkorrekturap{i}", "Settlement Korrektur AP [ct/kWh]", 3, false);
                //CreateDecimalField(service, entityLogicalName, $"arvato_vertriebsmargeap{i}", "Vertriebsmarge AP [ct/kWh]", 3, false);
                //CreateDecimalField(service, entityLogicalName, $"arvato_provisionshoeheap{i}", "Provisionshöhe AP [ct/kWh]", 3, false);
                //CreateDecimalField(service, entityLogicalName, $"arvato_angebotspreisap{i}", "Angebotspreis AP [ct/kWh] (Auto)", 3, false, false);

                //CreateDecimalField(service, entityLogicalName, $"arvato_vertriebsmargegp{i}", "Vertriebsmarge GP [€/a]", 0, true);
                //CreateDecimalField(service, entityLogicalName, $"arvato_provisionshoehegp{i}", "Provisionshöhe GP [€/a]", 0, false);
                //CreateDecimalField(service, entityLogicalName, $"arvato_angebotspreisgp{i}", "Angebotspreis GP [€/a] (Auto)", 0, true, true);

                //CreateBooleanField(service, entityLogicalName, $"arvato_mehrmindermengenregelung{i}", "Mehr-/ Mindermengenregelung", false);

                //CreateDecimalField(service, entityLogicalName, $"arvato_toleranzbandplus{i}", "Toleranzband + [%]", 0, false);
                //CreateDecimalField(service, entityLogicalName, $"arvato_toleranzbandminus{i}", "Toleranzband - [%]", 0, false);
                //CreateDecimalField(service, entityLogicalName, $"arvato_zusaetzlichemargeap{i}", $"Zusätzliche Marge AP [€´ct/kWh]", 2, false);
                //CreateDecimalField(service, entityLogicalName, $"arvato_provisionshohegpjelst{i}", $"Provisionshöhe GP je Lst.", 2, false);

                CreateDecimalField(service, entityLogicalName, $"arvato_beschaffungsmengepeak{i}", $"Beschaffungsmenge Peak [MWh]", 2, false);
                CreateDecimalField(service, entityLogicalName, $"arvato_beschaffungsmengebase{i}", $"Beschaffungsmenge Base [MWh]", 2, false);
                CreateDecimalField(service, entityLogicalName, $"arvato_beschaffungspreispeak{i}", $"Beschaffungspreis Peak [€/MWh]", 2, false);
                CreateDecimalField(service, entityLogicalName, $"arvato_beschaffungspreisbase{i}", $"Beschaffungspreis Base [€/MWh]", 2, false);

            }
        }

        static void CreateDecimalField(IOrganizationService service, string entityName, string schemaName, string displayName, int precision, bool isRequired, bool isCalculated = false)
        {
            var attribute = new DecimalAttributeMetadata
            {
                SchemaName = schemaName,
                LogicalName = schemaName,
                DisplayName = new Label(displayName, 1031),
                RequiredLevel = new AttributeRequiredLevelManagedProperty(isRequired ? AttributeRequiredLevel.ApplicationRequired : AttributeRequiredLevel.None),
                Precision = precision,
                MinValue = -1000000000,
                MaxValue = 1000000000,
                //IsCalculated = isCalculated,
                SourceType = 0
            };

            var request = new CreateAttributeRequest
            {
                EntityName = entityName,
                Attribute = attribute
            };

            service.Execute(request);

            AddFieldToSolution(service, entityName, schemaName, "ArvatoSondervertragskunden"); // Replace with your solution unique name

            Console.WriteLine($"Successfully created Field {schemaName}");
        }

        static void CreateBooleanField(IOrganizationService service, string entityName, string schemaName, string displayName, bool isRequired)
        {
            var attribute = new BooleanAttributeMetadata
            {
                SchemaName = schemaName,
                LogicalName = schemaName,
                DisplayName = new Label(displayName, 1031),
                RequiredLevel = new AttributeRequiredLevelManagedProperty(isRequired ? AttributeRequiredLevel.ApplicationRequired : AttributeRequiredLevel.None),
                OptionSet = new BooleanOptionSetMetadata(
                    new OptionMetadata(new Label("Ja", 1031), 1),
                    new OptionMetadata(new Label("Nein", 1031), 0)
                )
            };

            var request = new CreateAttributeRequest
            {
                EntityName = entityName,
                Attribute = attribute
            };

            service.Execute(request);
        }
        static void AddFieldToSolution(IOrganizationService service, string entityLogicalName, string attributeLogicalName, string solutionUniqueName)
        {
            // Retrieve the attribute metadata to get its metadata ID
            var retrieveAttributeRequest = new RetrieveAttributeRequest
            {
                EntityLogicalName = entityLogicalName,
                LogicalName = attributeLogicalName,
                RetrieveAsIfPublished = true
            };

            var response = (RetrieveAttributeResponse)service.Execute(retrieveAttributeRequest);
            var attributeMetadataId = response.AttributeMetadata.MetadataId;

            if (attributeMetadataId.HasValue)
            {
                var addReq = new AddSolutionComponentRequest
                {
                    ComponentType = 2, // 2 = Attribute (field)
                    ComponentId = attributeMetadataId.Value,
                    SolutionUniqueName = solutionUniqueName,
                    AddRequiredComponents = false
                };

                service.Execute(addReq);
            }
        }
    }

    public class ContractAccountExcelRecord
    {
        public string VKONT { get; set; }
        public string GPART { get; set; }
        public string OPBUK { get; set; }
    }

    public class ContractAccountUpdateResult
    {
        public string VKONT { get; set; }
        public string OPBUK { get; set; }
        public string BusinessUnitName { get; set; }
        public string BusinessUnitId { get; set; }
        public string ContractAccountId { get; set; }
        public string OldBusinessUnitId { get; set; }
        public string Status { get; set; }
        public string ErrorMessage { get; set; }
    }

    public class FieldCleaningRecord
    {
        public string TableName { get; set; }
        public string FieldName { get; set; }
        public string RecordId { get; set; }
        public string CurrentValue { get; set; }
        public string NewValue { get; set; }
        public string Status { get; set; }
        public string ErrorMessage { get; set; }
    }

    public class EntityUpdateCounter
    {
        public string EntityName { get; set; }
        public string FieldName { get; set; }
        public int TotalFound { get; set; }
        public int SuccessfulUpdates { get; set; }
        public int FailedUpdates { get; set; }
    }
}
