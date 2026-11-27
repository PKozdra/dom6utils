package dom6utils;
/* This file is part of dom6utils.
 *
 * dom6utils is free software: you can redistribute it and/or modify
 * it under the terms of the GNU General Public License as published by
 * the Free Software Foundation, either version 3 of the License, or
 * (at your option) any later version.
 *
 * dom6utils is distributed in the hope that it will be useful,
 * but WITHOUT ANY WARRANTY; without even the implied warranty of
 * MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the
 * GNU General Public License for more details.
 *
 * You should have received a copy of the GNU General Public License
 * along with dom6utils.  If not, see <http://www.gnu.org/licenses/>.
 */
import java.io.BufferedWriter;
import java.io.FileOutputStream;
import java.io.IOException;
import java.util.ArrayList;
import java.util.HashMap;
import java.util.List;
import java.util.Map;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import dom6utils.CSVWriter.Delimiter;
import dom6utils.CSVWriter.SSType;

public class FortStatIndexer extends AbstractStatIndexer {
	public static final long FORT = 0x03147340L;
	public static final long FORT_SIZE = 40l;
	public static final int FORT_MAX = 50;

	public static String[] fort_columns = {"id", "name", "sprite", "mapsprite", "buildtime", "cost", "compoints", "recpoints", "admin", "def", "supply", "guards", "upgrade", "fortera", "landonly", "uwonly", "ice", "magicwalls", "flags", "end"};

	public static void main(String[] args) {
		run();
	}

	public static void run() {
		List<Map<String, Object>> forts = new ArrayList<Map<String, Object>>();
		try {
			for (int id = 1; id < FORT_MAX; id++) {
				long start = FORT + id * FORT_SIZE;
				long namePointer = getBytes8(start);
				if (namePointer == 0) {
					break;
				}
				String name = getString(namePointer - Starts.DESC_OFFSET);
				if (name.equals("end")) {
					break;
				}
				if (name.equals("xxx")) {
					continue;
				}
				long flags = getBytes4(start + 32) & 0xffffffffL;
				int fortera = 4;
				for (int era = 0; era < 4; era++) {
					if ((flags & (0x40L << era)) != 0) {
						fortera = era;
						break;
					}
				}
				Map<String, Object> fort = new HashMap<String, Object>();
				fort.put("id", id);
				fort.put("name", name);
				fort.put("sprite", getBytes2(start + 8));
				fort.put("mapsprite", getBytes2(start + 10));
				fort.put("buildtime", getBytes2(start + 12));
				fort.put("cost", getBytes2(start + 14));
				fort.put("compoints", getBytes2(start + 16) - 1);
				fort.put("recpoints", getBytes2(start + 18));
				fort.put("admin", getBytes2(start + 20));
				fort.put("def", getBytes2(start + 22));
				fort.put("supply", getBytes2(start + 24));
				fort.put("guards", getBytes2(start + 26));
				fort.put("upgrade", getBytes2(start + 28));
				fort.put("fortera", fortera);
				fort.put("landonly", (flags & 0x20L) != 0 ? 1 : 0);
				fort.put("uwonly", (flags & 0x10000L) != 0 ? 1 : 0);
				fort.put("ice", (flags & 0x80000L) != 0 ? 1 : 0);
				fort.put("magicwalls", (flags & 0x100000L) != 0 ? 1 : 0);
				fort.put("flags", flags);
				forts.add(fort);
			}

			CSVWriter.createCSVOutputDirectory();

			XSSFWorkbook wb = new XSSFWorkbook();
			FileOutputStream fos = CSVWriter.getFOS("forts", SSType.XLSX);
			BufferedWriter csv = CSVWriter.getBFW("forts", SSType.CSV);
			XSSFSheet sheet = wb.createSheet();

			XSSFRow header = sheet.createRow(0);
			for (int i = 0; i < fort_columns.length; i++) {
				header.getCell(i, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK).setCellValue(fort_columns[i]);
			}
			int rowNum = 1;
			for (Map<String, Object> fort : forts) {
				XSSFRow row = sheet.createRow(rowNum);
				for (int i = 0; i < fort_columns.length; i++) {
					Object object = fort.get(fort_columns[i]);
					if (object != null) {
						row.getCell(i, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK).setCellValue(object.toString());
					}
				}
				rowNum++;
			}
			wb.write(fos);
			fos.close();
			CSVWriter.writeSimpleCSV(sheet, csv, Delimiter.TAB);
			csv.close();
			wb.close();
		} catch (IOException e) {
			e.printStackTrace();
		}
	}
}
