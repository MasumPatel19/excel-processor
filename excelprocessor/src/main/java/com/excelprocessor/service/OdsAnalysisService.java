package com.excelprocessor.service;

import com.fasterxml.jackson.databind.JsonNode;
import com.fasterxml.jackson.databind.ObjectMapper;
import com.fasterxml.jackson.databind.node.ObjectNode;
import org.apache.logging.log4j.LogManager;
import org.apache.logging.log4j.Logger;
import org.apache.poi.ss.usermodel.*;
import org.apache.poi.ss.util.CellReference;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.springframework.stereotype.Service;

import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.io.InputStream;
import java.util.HashMap;
import java.util.Map;
import java.util.regex.Matcher;
import java.util.regex.Pattern;

@Service
public class OdsAnalysisService {

    private static final Logger logger = LogManager.getLogger(OdsAnalysisService.class);
    private static final String OUTPUT_DIR = "/home/dhaval/code/temp/excelprocessor/excelprocessor/src/main/resources";

    /**
     * Analyzes an XLSX file and counts formula occurrences
     * @param inputStream InputStream of the XLSX file
     * @param fileName Original filename
     * @return Map containing formula counts
     */
    public Map<String, Object> analyzeOdsFile(InputStream inputStream, String fileName) throws IOException {
        logger.info("analyzeOdsFile method invoked for file: {}", fileName);

        Map<String, Integer> formulaCounts = new HashMap<>();
        Map<String, Integer> customFormulaCounts = new HashMap<>();
        Map<String, JsonNode> formulaMap = new HashMap<>(); // Formula map similar to Template.java
        ObjectMapper objectMapper = new ObjectMapper();
        int totalFormulas = 0;
        int totalSheets = 0;

        try (Workbook workbook = new XSSFWorkbook(inputStream)) {
            totalSheets = workbook.getNumberOfSheets();

            // Process each sheet
            for (int i = 0; i < workbook.getNumberOfSheets(); i++) {
                Sheet sheet = workbook.getSheetAt(i);
                String sheetName = sheet.getSheetName();
                if (sheetName == null || sheetName.isEmpty()) {
                    sheetName = "Sheet" + (i + 1);
                }

                // Process rows to extract formulas
                processSheetForFormulas(sheet, formulaCounts, customFormulaCounts, formulaMap, objectMapper, sheetName);
            }

            // Count total formulas
            totalFormulas = formulaCounts.values().stream().mapToInt(Integer::intValue).sum() +
                           customFormulaCounts.values().stream().mapToInt(Integer::intValue).sum();

        } catch (Exception e) {
            logger.error("Error analyzing XLSX file: {}", e.getMessage(), e);
            throw new IOException("Failed to analyze XLSX file: " + e.getMessage(), e);
        }

        // Build result map
        Map<String, Object> result = new HashMap<>();
        result.put("fileName", fileName);
        result.put("totalSheets", totalSheets);
        result.put("totalFormulas", totalFormulas);
        result.put("standardFormulas", formulaCounts);
        result.put("customFormulas", customFormulaCounts);
        result.put("formulaMap", formulaMap); // Add formulaMap similar to Template.java structure
        result.put("analysisTimestamp", System.currentTimeMillis());

        return result;
    }

    /**
     * Processes a sheet to extract and count formulas, building formulaMap
     */
    private void processSheetForFormulas(Sheet sheet, Map<String, Integer> formulaCounts,
                                        Map<String, Integer> customFormulaCounts, 
                                        Map<String, JsonNode> formulaMap,
                                        ObjectMapper objectMapper, String sheetName) {
        for (Row row : sheet) {
            if (row == null) continue;
            
            for (Cell cell : row) {
                if (cell == null) continue;
                
                // Get cell reference
                String cellRef = new CellReference(cell).formatAsString();
                
                // Check if cell contains a formula
                if (cell.getCellType() == CellType.FORMULA) {
                    String formulaString = cell.getCellFormula();
                    if (formulaString != null && !formulaString.isEmpty()) {
                        processFormula(formulaString, formulaCounts, customFormulaCounts);
                        addToFormulaMap(cellRef, formulaString, formulaMap, objectMapper);
                    }
                }
                
                // Also check cell value for custom formulas in text (like Q.GETT, Q.PUSHT)
                if (cell.getCellType() == CellType.STRING) {
                    String cellValue = cell.getStringCellValue();
                    if (cellValue != null && (cellValue.contains("Q.GETT") || 
                                             cellValue.contains("Q.PUSHT") || 
                                             cellValue.contains("Q.GET") ||
                                             cellValue.contains("Q.PUSH"))) {
                        processCustomFormula(cellValue, customFormulaCounts);
                        addToFormulaMap(cellRef, cellValue, formulaMap, objectMapper);
                    }
                }
            }
        }
    }


    /**
     * Adds formula to formulaMap in the format similar to Template.java
     */
    private void addToFormulaMap(String cellRef, String formulaString, Map<String, JsonNode> formulaMap,
                                 ObjectMapper objectMapper) {
        // Remove 'of:' prefix if present
        String cleanFormula = formulaString.replaceFirst("^of:", "");
        
        // Determine formula type
        String formulaType = determineFormulaType(cleanFormula);
        
        // Create JsonNode similar to Template.java structure
        ObjectNode formulaNode = objectMapper.createObjectNode();
        formulaNode.put("type", formulaType);
        formulaNode.put("formulaString", cleanFormula);
        
        formulaMap.put(cellRef, formulaNode);
    }

    /**
     * Determines the formula type based on formula content
     */
    private String determineFormulaType(String formula) {
        // Check for custom functions first (case-insensitive check)
        String upperFormula = formula.toUpperCase();
        if (upperFormula.contains("Q.GETT(")) {
            return "GETT";
        } else if (upperFormula.contains("Q.PUSHT(")) {
            return "PUSHT";
        } else if (upperFormula.contains("Q.GET(")) {
            return "GET";
        } else if (upperFormula.contains("Q.PUSH(")) {
            return "PUSH";
        } else {
            // For standard Excel functions, default to "GET" type
            // This matches the pattern in Template.java where most formulas are type "GET"
            return "GET";
        }
    }


    /**
     * Processes standard formulas (EOMONTH, SUM, IFERROR, etc.)
     */
    private void processFormula(String formula, Map<String, Integer> formulaCounts,
                               Map<String, Integer> customFormulaCounts) {
        // Remove 'of:' prefix if present
        String cleanFormula = formula.replaceFirst("^of:", "");

        // Extract function names using regex
        Pattern pattern = Pattern.compile("([A-Z_]+)\\s*\\(");
        Matcher matcher = pattern.matcher(cleanFormula);

        while (matcher.find()) {
            String functionName = matcher.group(1);
            
            // Check if it's a custom function
            if (functionName.startsWith("Q.") || functionName.equals("GETT") || 
                functionName.equals("PUSHT") || functionName.equals("GET") || 
                functionName.equals("PUSH")) {
                // Extract full custom function call
                Pattern customPattern = Pattern.compile("Q\\.(GETT|PUSHT|GET|PUSH)\\s*\\(");
                Matcher customMatcher = customPattern.matcher(cleanFormula);
                if (customMatcher.find()) {
                    String customFunc = "Q." + customMatcher.group(1);
                    customFormulaCounts.put(customFunc, customFormulaCounts.getOrDefault(customFunc, 0) + 1);
                }
            } else {
                // Standard function
                formulaCounts.put(functionName, formulaCounts.getOrDefault(functionName, 0) + 1);
            }
        }
    }

    /**
     * Processes custom formulas from text content
     */
    private void processCustomFormula(String textContent, Map<String, Integer> customFormulaCounts) {
        // Extract Q.GETT, Q.PUSHT, Q.GET, Q.PUSH patterns
        Pattern pattern = Pattern.compile("Q\\.(GETT|PUSHT|GET|PUSH)\\s*\\(");
        Matcher matcher = pattern.matcher(textContent);
        
        while (matcher.find()) {
            String customFunc = "Q." + matcher.group(1);
            customFormulaCounts.put(customFunc, customFormulaCounts.getOrDefault(customFunc, 0) + 1);
        }
    }

    /**
     * Writes analysis result to JSON file
     * @param analysisResult Analysis result map
     * @return Path to the written JSON file
     */
    public String writeAnalysisToJson(Map<String, Object> analysisResult) throws IOException {
        logger.info("writeAnalysisToJson method invoked");

        // Ensure output directory exists
        File outputDir = new File(OUTPUT_DIR);
        if (!outputDir.exists()) {
            outputDir.mkdirs();
        }

        // Generate filename with timestamp
        String fileName = (String) analysisResult.get("fileName");
        String baseName = fileName != null && fileName.contains(".") 
                ? fileName.substring(0, fileName.lastIndexOf('.')) 
                : "xlsx_analysis";
        String jsonFileName = baseName + "_analysis_" + System.currentTimeMillis() + ".json";
        File jsonFile = new File(outputDir, jsonFileName);

        // Convert map to JSON and write
        ObjectMapper objectMapper = new ObjectMapper();
        ObjectNode jsonNode = objectMapper.valueToTree(analysisResult);

        try (FileOutputStream fos = new FileOutputStream(jsonFile)) {
            objectMapper.writerWithDefaultPrettyPrinter().writeValue(fos, jsonNode);
        }

        logger.info("Analysis JSON written to: {}", jsonFile.getAbsolutePath());
        return jsonFile.getAbsolutePath();
    }
}

