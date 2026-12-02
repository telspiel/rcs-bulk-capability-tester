package com.vts.rcs.bulk.capablity.tester;

import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.FileReader;
import java.io.FileWriter;
import java.io.IOException;
import java.nio.file.Paths;
import java.util.ArrayList;
import java.util.Date;
import java.util.HashSet;
import java.util.List;
import java.util.Objects;
import java.util.Set;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.DateUtil;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;
import org.json.JSONArray;
import org.json.JSONObject;
import org.slf4j.Logger;
import org.slf4j.LoggerFactory;
import org.springframework.beans.factory.annotation.Autowired;
import org.springframework.beans.factory.annotation.Value;
import org.springframework.scheduling.annotation.Scheduled;
import org.springframework.stereotype.Component;

import com.fasterxml.jackson.databind.ObjectMapper;
import com.opencsv.CSVReader;
import com.opencsv.exceptions.CsvValidationException;
import com.vts.rcs.domain.jio.router.impl.JioCxNumberCapablityCheckImpl;
import com.vts.rcs.domain.jio.router.impl.JioNumberCapablityCheckImpl;
import com.vts.rcs.domain.platform.NumberCapabilityInfo;
import com.vts.rcs.domain.platform.RcsEnabledNumbers;
import com.vts.rcs.domain.platform.RcsEnabledNumbers.RcsEnableNumbers;
import com.vts.rcs.domain.platform.VtBot;
import com.vts.rcs.domain.platform.VtBot.OperatorData;
import com.vts.rcs.domain.platform.VtCampaignInfo;
import com.vts.rcs.domain.repository.NumberCapabilityInfoRepository;
import com.vts.rcs.domain.service.BotService;
import com.vts.rcs.domain.service.NumberCapabilityInfoService;
import com.vts.rcs.domain.service.RcsEnabledNumberService;
import com.vts.rcs.domain.service.VtCampaignInfoService;

@Component
public class ExcelProcessor {
	private final Logger logger = LoggerFactory.getLogger(getClass());

	@Autowired
	private NumberCapabilityInfoService numberCapabilityInfoService;

	@Autowired
	private NumberCapabilityInfoRepository numberCapabilityInfoRepository;

	@Autowired
	private BotService botService;

	@Autowired
	private VtCampaignInfoService vtCampaignInfoService;

	@Autowired
	private RcsEnabledNumberService rcsEnabledNumberService;

	@Autowired
	private JioNumberCapablityCheckImpl jioNumberCapablityCheckImpl;

	@Autowired
	private JioCxNumberCapablityCheckImpl jiocxNumberCapablityCheckImpl;

	@Autowired
	ObjectMapper objectMapper;

	@Value("${file.upload-dir}")
	private String uploadDir;

	private static final int BATCH_SIZE = 10_000;

	@Scheduled(fixedRate = 300000)
	public void scanAndProcessFiles() {
		List<NumberCapabilityInfo> filesToProcess = numberCapabilityInfoService.findPendingNumberCapabilityData();
		if (filesToProcess.isEmpty()) {
			logger.info("No new files found.");
			return;
		}

		for (NumberCapabilityInfo fileInfo : filesToProcess) {
			VtCampaignInfo campaignInfo = null;
			String botName = null;

			if (fileInfo.getCampaignName() != null) {
				campaignInfo = vtCampaignInfoService.getCampaignInfoByCampaignNameAndUserId(fileInfo.getUserId(),
						fileInfo.getCampaignName());
				botName = campaignInfo.getBotName();

			} else {
				VtBot vtBot = botService.getBotDataByBotObjectId(fileInfo.getBotId());
				botName = vtBot.getBotName();

			}
			File file = new File(fileInfo.getFileName());

			if (file.exists()) {
				fileInfo.setStatus("P"); // Mark as Processing
				numberCapabilityInfoRepository.save(fileInfo);

				// Detect file type and process accordingly
				if (file.getName().endsWith(".csv")) {
					processCsvFile(file, botName, fileInfo, campaignInfo);
				} else if (file.getName().endsWith(".xlsx")) {
					processExcelFile(file, botName, fileInfo, campaignInfo);
				} else {
					logger.info("Unsupported file format: {} ", file.getName());
					continue;
				}

				NumberCapabilityInfo numberInfo = numberCapabilityInfoService
						.getNumberCapablityInfoById(fileInfo.getId());
				numberInfo.setStatus("C");
				numberCapabilityInfoRepository.save(numberInfo);
			} else {
				logger.info("File not found: {} ", fileInfo.getFileName());
			}
		}
	}

	// Process Excel File (.xlsx)
	public void processExcelFile(File file, String botName, NumberCapabilityInfo fileInfo,
			VtCampaignInfo campaignInfo) {
		try (FileInputStream fis = new FileInputStream(file); Workbook workbook = new XSSFWorkbook(fis)) {
			VtBot vtBot = botService.getBotDataByBotName(botName);
			String clientId = null;
			String clientSecert = null;
			String operatorName = null;
			String callingUrl = null;

			if (vtBot != null) {
				ArrayList<OperatorData> operatorDataList = vtBot.getOperatorData();
				for (OperatorData operatorData : operatorDataList) {
					if (operatorData.getOperatorName().equalsIgnoreCase("RELIANCE_JIO")) {
						clientId = operatorData.getOperatorBotId();
						clientSecert = operatorData.getOperatorBotSecret();
						operatorName = operatorData.getOperatorName();

						break;
					}
					if (operatorData.getOperatorName().equalsIgnoreCase("JIO_CX")) {
						clientId = operatorData.getOperatorBotId();
						clientSecert = operatorData.getOperatorBotSecret();
						operatorName = operatorData.getOperatorName();
						callingUrl = operatorData.getCapabiltyUrl();
						break;
					}

				}

			}
			Sheet sheet = workbook.getSheetAt(0);
			Set<String> batch = new HashSet<>();

			for (Row row : sheet) {
				if (row.getRowNum() == 0)
					continue; // Skip header row

				String data = getCellValue(row.getCell(0));
				String mobileNumber = normalizeMobile(data);
				// logger.info("row number : {} and mobileNumber {}", row.getRowNum(),
				// mobileNumber);

				if (campaignInfo != null) {
					if (batch.contains(mobileNumber)) {
						appendToCsv(campaignInfo.getDuplicateNumbersFileName(), mobileNumber);
					}
				}

				batch.add(mobileNumber);
				batch.removeIf(Objects::isNull);
				if (batch.size() == BATCH_SIZE) {
					sendBatchToApi(clientId, clientSecert, batch, clientId, fileInfo, operatorName, callingUrl);
					batch.clear(); // Reset batch
				}
			}

			if (!batch.isEmpty()) {
				sendBatchToApi(clientId, clientSecert, batch, clientId, fileInfo, operatorName, callingUrl);
			}

			logger.info("Processing completed for: {} ", file.getName());

		} catch (Exception e) {
			logger.info("Error processing Excel file : {}  and error : {}", file.getName(), e.getMessage());
		}
	}

	public static String normalizeMobile(String number) {
		if (number == null)
			return null;

		number = number.trim().replaceAll("\\s+", "");

		if (number.length() == 10 && number.matches("[6-9]\\d{9}")) {
			return "+91" + number;
		} else if (number.length() == 12 && number.startsWith("91") && number.substring(2).matches("[6-9]\\d{9}")) {
			return "+" + number;
		} else if (number.length() == 13 && number.startsWith("+91") && number.substring(3).matches("[6-9]\\d{9}")) {
			return number;
		} else {
			// Invalid format
			return null;
		}
	}

	// Process CSV File (.csv)
	public void processCsvFile(File file, String botName, NumberCapabilityInfo fileInfo, VtCampaignInfo campaignInfo) {
		try (FileReader fileReader = new FileReader(file); CSVReader csvReader = new CSVReader(fileReader)) {
			VtBot vtBot = botService.getBotDataByBotName(botName);
			String clientId = null;
			String clientSecert = null;
			String operatorName = null;
			String capablityCheckUrl = null;
			if (vtBot != null) {
				ArrayList<OperatorData> operatorDataList = vtBot.getOperatorData();
				for (OperatorData operatorData : operatorDataList) {
					if (operatorData.getOperatorName().equalsIgnoreCase("RELIANCE_JIO")) {
						clientId = operatorData.getOperatorBotId();
						clientSecert = operatorData.getOperatorBotSecret();
						operatorName = operatorData.getOperatorName();

						break;
					}
					if (operatorData.getOperatorName().equalsIgnoreCase("JIO_CX")) {
						clientId = operatorData.getOperatorBotId();
						clientSecert = operatorData.getOperatorBotSecret();
						operatorName = operatorData.getOperatorName();
						capablityCheckUrl = operatorData.getCapabiltyUrl();

						break;
					}

				}

			}
			Set<String> batch = new HashSet<>();
			String[] nextLine;
			boolean isFirstRow = true;

			while ((nextLine = csvReader.readNext()) != null) {
				if (isFirstRow) { // Skip header row
					isFirstRow = false;
					continue;
				}
				String data = nextLine[0];
				String mobileNumber = normalizeMobile(data);
				if (campaignInfo != null) {
					if (batch.contains(mobileNumber)) {
						appendToCsv(campaignInfo.getDuplicateNumbersFileName(), mobileNumber);

					}
				}

				batch.add(mobileNumber);

				if (batch.size() == BATCH_SIZE) {
					sendBatchToApi(clientId, clientSecert, batch, clientId, fileInfo, operatorName, capablityCheckUrl);
					batch.clear(); // Reset batch
				}
			}

			if (!batch.isEmpty()) {
				sendBatchToApi(clientId, clientSecert, batch, clientId, fileInfo, operatorName, capablityCheckUrl);
			}

			logger.info("Processing completed for: {}", file.getName());

		} catch (IOException | CsvValidationException e) {
			logger.info("Error processing CSV file : {} and error : {}", file.getName(), e.getMessage());
		}
	}

	// Helper method to extract data from Excel cell safely
	private String getCellValue(Cell cell) {
		if (cell == null)
			return "";

		switch (cell.getCellType()) {
		case STRING:
			return cell.getStringCellValue();
		case NUMERIC:
			if (DateUtil.isCellDateFormatted(cell)) {
				return cell.getDateCellValue().toString(); // Convert date to string
			} else {
				return String.valueOf((long) cell.getNumericCellValue()); // Convert number to string
			}
		case BOOLEAN:
			return String.valueOf(cell.getBooleanCellValue());
		case FORMULA:
			return cell.getCellFormula(); // Returns the formula itself
		default:
			return "";
		}
	}

	// Calls external API in batches
	private void sendBatchToApi(String userName, String password, Set<String> batch, String botId,
			NumberCapabilityInfo numberCapabilityInfo, String operatorName, String url) {
		try {
			String response = null;
			JSONArray contactsArray = null;

			if ("RELIANCE_JIO".equalsIgnoreCase(operatorName)) {
				response = jioNumberCapablityCheckImpl.bulkNumberCapabilityUrlCaller(userName, password, batch);
				contactsArray = extractContactsFromJio(response);

			} else if ("JIO_CX".equalsIgnoreCase(operatorName)) {
				response = jiocxNumberCapablityCheckImpl.bulkNumberCapabilityUrlCaller(userName, password, batch, url);
				contactsArray = extractContactsFromJioCx(response);
			}  else {
				logger.warn("Unknown operator: {}", operatorName);
				return;
			}

			if (contactsArray == null || contactsArray.isEmpty()) {
				logger.info("No RCS enabled contacts found for operator: {}", operatorName);
				return;
			}

			logger.info("RCS Enabled Contacts Size for {}: {}", operatorName, contactsArray.length());
			String rcsEnabledFile = Paths.get(uploadDir, numberCapabilityInfo.getRcsEnabledFileName()).toString();
			String rcsDisabledFile = Paths.get(uploadDir,numberCapabilityInfo.getRcsDisabledFileName()).toString();

			for (int i = 0; i < contactsArray.length(); i++) {
				String phoneNumber = contactsArray.optString(i, null);
				if (phoneNumber == null || phoneNumber.isEmpty())
					continue;

				saveRcsNumber(botId, phoneNumber, numberCapabilityInfo);
				writeToFile(rcsEnabledFile, phoneNumber);
			}
		} catch (Exception e) {
			logger.error("Error occurred while processing batch for operator {}: {}", operatorName, e.getMessage(), e);
		}
	}

	private JSONArray extractContactsFromJio(String response) {
		try {
			logger.info("Response from operator : {}", response);
			JSONObject jsonObject = new JSONObject(response);
			int totalSample = jsonObject.optInt("totalRandomSampleUserCount", 0);
			int reachableSample = jsonObject.optInt("reachableRandomSampleUserCount", 0);

			logger.info("JIO: totalRandomSampleUserCount = {}, reachableRandomSampleUserCount = {}", totalSample,
					reachableSample);

			return jsonObject.optJSONArray("reachableUsers");
		} catch (Exception e) {
			logger.error("Failed to parse JIO response: {}", e.getMessage(), e);
			return null;
		}
	}

	private JSONArray extractContactsFromJioCx(String response) {
		try {
			logger.info("Response from operator : {}", response);

			// Directly parse the response as JSONArray
			return new JSONArray(response);

		} catch (Exception e) {
			logger.error("Failed to parse JIO response: {}", e.getMessage(), e);
			return null;
		}
	}

	private void saveRcsNumber(String botId, String phoneNumber, NumberCapabilityInfo info) {
		RcsEnableNumbers rcs = new RcsEnableNumbers();
		rcs.setPhoneNumber(phoneNumber);
		rcs.setBotId(botId);
		rcs.setCampaignName(info.getCampaignName());

		RcsEnabledNumbers rcsEnableNumber = new RcsEnabledNumbers();
		rcsEnableNumber.setId(rcs);
		rcsEnableNumber.setCreatedDate(new Date());

		rcsEnabledNumberService.saveNumbers(rcsEnableNumber);
	}

	private void writeToFile(String filePath, String phoneNumber) {
		try {
			if (filePath.endsWith(".csv")) {
				appendToCsv(filePath, phoneNumber);
			} else if (filePath.endsWith(".xlsx")) {
				appendToExcel(filePath, phoneNumber);
			} else {
				logger.error("Unsupported file format: {}", filePath);
			}
		} catch (Exception e) {
			logger.error("Failed to write phone number {} to file {}: {}", phoneNumber, filePath, e.getMessage(), e);
		}
	}

	private void appendToCsv(String filePath, String phoneNumber) {
		try (FileWriter writer = new FileWriter(filePath, true)) {
			writer.write(phoneNumber + System.lineSeparator());
			logger.info("Mobile Number added to CSV file: " + filePath);
		} catch (IOException e) {
			logger.error("Error writing to CSV file: " + filePath, e);
		}
	}

	private void appendToExcel(String filePath, String phoneNumber) {
		File file = new File(filePath);
		try (FileInputStream fis = new FileInputStream(file); Workbook workbook = new XSSFWorkbook(fis)) {

			Sheet sheet = workbook.getSheetAt(0);
			int lastRowNum = sheet.getLastRowNum();
			Row newRow = sheet.createRow(lastRowNum + 1);
			newRow.createCell(0).setCellValue(phoneNumber);

			try (FileOutputStream fos = new FileOutputStream(file)) {
				workbook.write(fos);
			}

			logger.info("Mobile Number added to Excel file: " + filePath);
		} catch (IOException e) {
			logger.error("Error writing to Excel file: " + filePath, e);
		}
	}

}
