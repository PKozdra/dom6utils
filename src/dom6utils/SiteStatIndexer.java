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
import java.io.BufferedReader;
import java.io.BufferedWriter;
import java.io.FileInputStream;
import java.io.FileNotFoundException;
import java.io.FileOutputStream;
import java.io.FileWriter;
import java.io.IOException;
import java.io.InputStreamReader;
import java.io.Reader;
import java.util.ArrayList;
import java.util.List;
import java.util.Map;
import java.util.TreeMap;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import dom6utils.CSVWriter.Delimiter;
import dom6utils.CSVWriter.SSType;

public class SiteStatIndexer extends AbstractStatIndexer {
	public static String[] site_columns = {"id", "name", "rarity", "loc", "level", "path", "F", "A", "W", "E", "S", "D", "N", "G", "B", "gold", "thronegold", "res", 
			"supply", "decunrest", "xp", "lab", "fort", "scale1", "scale2", "dominion", "goddomchaos", "goddomlazy", "goddomcold", "goddomdeath", "goddommisfortune", "goddomdrain", 
			"blessfireres", "blesscoldres", "blessshockres", "blesspoisres", "blessstr", "prec", "blessmor", "blessdtv", "blessatt", "blessdarkvis", "blessanimawe", "rit", "ritrng", 
			"homemon1", "homemon2", "homemon3", "homemon4", "homemon5", "voidgate", "sum1", "n_sum1", "sum2", "n_sum2", "sum3", "n_sum3", "conjcost", "altcost", "evocost", 
			"constcost", "enchcost", "thaucost", "bloodcost", "heal", "disease", "curse", "horrormark", "holyfire", "holypower", "scry", "adventureruin", "sum4", "n_sum4", 
			"homecom1", "homecom2", "homecom3", "homecom4", "homecom5", "mon1", "mon2", "mon3", "mon4", "mon5", "com1", "com2", "com3", "com4", "com5", "reveal", 
			"defunit1", "defunit2", "blessdef", "F2", "A2", "W2", "E2", "S2", "D2", "N2", "B2", "awe", "blessreinvig", "airshield", "provdefcom", 
			"domwar", "sprite", "nat", "natmon","natcom", "cluster","wild", "rituallevelmodifier",
			"recallgod", "magicresistancebonus", "minegold", "scorch", "evil", "scryrange", "addtolimitedrecruitment", "ageratereduction", "dragonlord", "corpselord", "ivylord", "maximizeorder",
			"pdconscript", "blessmr", "bringres", "recpoints", "recpointpercent", "recpointpercentcmd", "agingpercent", "unaging", "popgrowth", "temple", "defmult", "defcom", "artifactyearning", "blesshp", "blessairshld", "blessawe", "blessprec", 
			"G2", "claim", "firerange", "airrange", "waterrange", "earthrange", "astralrange", "deathrange", "naturerange", "glamourrange", "bloodrange", "elementrange", "sorceryrange", "allrange", "nat_2", "onimountain", 
			"end"};																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																									

	private static String[][] KNOWN_SITE_ATTRS = {
			{"1000", "temple"},
			{"E100", "defmult"},
			{"E700", "defcom"},
			{"9102", "artifactyearning"},
			{"ED03", "blesshp"},
			{"F403", "blessairshld"},
			{"F603", "blessawe"},
			{"F803", "blessprec"},
			{"2602", "summon"},
			{"2702", "summon2"},
			{"2802", "summon3"},
			{"2902", "summon4"},
			{"2A02", "summon5"},
			{"2B02", "summon6"},
			{"2C02", "summon7"},
			{"2D02", "summon8"},
			{"2E02", "summon9"},
			{"2F02", "summon10"},
			
			{"1A00", "recpoints"},
			{"6D01", "pdconscript"},
			{"EB03", "blessmr"},
			{"8001", "bringres"},
			{"0D00", "gold"},
			{"9302", "thronegold"},
			{"C702", "recpointpercent"},
			{"C802", "recpointpercentcmd"},
			{"C902", "agingpercent"},
			{"FC03", "unaging"},
			{"1B00", "popgrowth"},
			
			{"0100", "F"},
			{"0200", "A"},
			{"0300", "W"},
			{"0400", "E"},
			{"0500", "S"},
			{"0600", "D"},
			{"0700", "N"},
			{"0800", "G"},
			{"0900", "B"},
			{"0E00", "res"},
			{"1400", "supply"},
			{"1300", "decunrest"},
			{"1600", "xp"},
			{"0F00", "lab"},
			{"1100", "fort"},
			{"1E00", "homecom#"},
			{"1D00", "homemon#"},
			{"0C00", "com#"},
			{"0B00", "mon#"},
			{"3C00", "conjcost"},
			{"3D00", "altcost"},
			{"3E00", "evocost"},
			{"3F00", "constcost"},
			{"4000", "enchcost"},
			{"4100", "thaucost"},
			{"4200", "bloodcost"},
			{"4600", "heal"},
			{"1500", "disease"},
			{"4700", "curse"},
			{"1800", "horrormark"},
			{"4400", "holyfire"},
			{"4300", "holypower"},
			{"4800", "scry"},
			{"C000", "adventureruin"},
			{"3900", "voidgate"},
			{"1501", "dominion"},
			{"1901", "goddomchaos"},
			{"1A01", "goddomlazy"},
			{"1B01", "goddomcold"},
			{"1C01", "goddomdeath"},
			{"1D01", "goddommisfortune"},
			{"1E01", "goddomdrain"},
			{"EF03", "blessfireres"},
			{"F003", "blesscoldres"},
			{"EE03", "blessstr"},
			{"0402", "prec"},
			{"E803", "blessmor"},
			{"F103", "blessshockres"},
			{"EC03", "blessdtv"},
			{"E903", "blessatt"},
			{"F203", "blesspoisres"},
			{"F703", "blessdarkvis"},
			{"F503", "blessanimawe"},
			{"1401", "claim"},
			{"0A01", "fortparts"},
			{"0601", "reveal"},
			{"E000", "defunit#"},
			{"EA03", "blessdef"},
			{"0202", "awe"},
			{"F303", "blessreinvig"},
			{"0002", "airshield"},
			{"4A00", "provdefcom"},
			{"7501", "nat"},
			{"7601", "natmon"},
			{"7701", "natcom"},
			{"1601", "cluster"},
			{"2401", "wild"},
			{"2A00", "domwar"},
			{"6A01", "rituallevelmodifier"},
			{"7101", "recallgod"},
			{"F701", "magicresistancebonus"},
			{"FA00", "firerange"},
			{"FB00", "airrange"},
			{"FC00", "waterrange"},
			{"FD00", "earthrange"},
			{"FE00", "astralrange"},
			{"FF00", "deathrange"},
			{"0001", "naturerange"},
			{"0101", "glamourrange"},
			{"0201", "bloodrange"},
			{"0301", "elementrange"},
			{"0401", "sorceryrange"},
			{"0501", "allrange"},
			
			{"6400", "decscalemax1"},
			{"6600", "decscale"},			
			{"6800", "decscalemax3"},
			{"6A00", "decscalemax4"},
			{"6700", "incscale"},
			{"6900", "incscalemax3"},
			{"6C00", "decscalemax5"},
			{"7000", "decscalemax7"},
			{"7902", "onimountain"},

			{"7F01", "minegold"},
			{"7602", "scorch"},
			
			{"2301", "evil"},
			{"4900", "scryrange"},
			{"7901", "addtolimitedrecruitment"},
			{"7E01", "ageratereduction"},
			{"8F01", "dragonlord"},
			{"8E01", "corpselord"},
			{"8D01", "ivylord"},
			{"9101", "maximizeorder"}
			
// 7902 is used only in code for the unused site effect 0x165. It isn't clear what this does, but it checks for End of Culture...
// E100 horses vale only, has something to do with the PD altering effects
// E700 spirit pact only, may be setting pd commander?

	};
	


	public static void main(String[] args) {
		run();
	}
	
	public static void run() {
		FileInputStream stream = null;
        List<Site> siteList = new ArrayList<Site>();

		try {
			BufferedWriter writer = new BufferedWriter(new FileWriter("sites.txt"));
			BufferedWriter writerUnknown = new BufferedWriter(new FileWriter("sitesUnknown.txt"));
	        long startIndex = Starts.SITE;
	        int ch;
			stream = new FileInputStream(EXE_NAME);			
			stream.skip(Starts.SITE);
			List<String> unknown = new ArrayList<String>();

			// Name
			InputStreamReader isr = new InputStreamReader(stream, "ISO-8859-1");
	        Reader in = new BufferedReader(isr);
	        int rowNumber = 1;
			while ((ch = in.read()) > -1) {
				StringBuffer name = new StringBuffer();
				while (ch != 0) {
					name.append((char)ch);
					ch = in.read();
				}
				if (name.length() == 0) {
					continue;
				}
				if (name.toString().equals("end")) {
					break;
				}
				in.close();

				Site site = new Site();
				site.parameters = new TreeMap<String, Object>();
				site.parameters.put("id", rowNumber);
				site.parameters.put("name", name.toString());
				short rarity = getBytes1(startIndex + 46);
				site.parameters.put("rarity", rarity == -1 ? "0" : rarity);
				site.parameters.put("loc", getBytes4(startIndex + 304));
				site.parameters.put("level", getBytes2(startIndex + 44));
				String[] paths = {"Fire", "Air", "Water", "Earth", "Astral", "Death", "Nature", "Glamour", "Blood", "Holy"};
				int[] spriteOffset = {1, 10, 19, 29, 41, 48, 57, 68, 82, 91};
				short path = getBytes1(startIndex + 42);
				short sprite = getBytes1(startIndex + 40);
				site.parameters.put("path", path == -1 ? "" : paths[path]);
				site.parameters.put("sprite", path == -1 ? "" : spriteOffset[path] + sprite);
				
				List<AttributeValue> attributes = getAttributes(startIndex + Starts.SITE_ATTRIBUTE_OFFSET);
				int claimPosition = attributes.contains(new AttributeValue("1401")) ? attributes.get(attributes.indexOf(new AttributeValue("1401"))).positions.get(0) : -1;
				for (AttributeValue attr : attributes) {
					boolean found = false;
					for (int x = 0; x < KNOWN_SITE_ATTRS.length; x++) {
						if (KNOWN_SITE_ATTRS[x][0].equals(attr.attribute)) {
							found = true;
							if (KNOWN_SITE_ATTRS[x][1].endsWith("#")) {
								int i = 1;
								for (String value : attr.values) {
									site.parameters.put(KNOWN_SITE_ATTRS[x][1].replace("#", i+""), Integer.parseInt(value));
									i++;
								}
							} else {
								switch (KNOWN_SITE_ATTRS[x][1]) {
								case ("conjcost"):
								case ("altcost"):
								case ("evocost"):
								case ("constcost"):
								case ("enchcost"):
								case ("thaucost"):
								case ("bloodcost"):
								case ("heal"):
								case ("disease"):
								case ("curse"):
								case ("horrormark"):
								case ("holyfire"):
								case ("holypower"):
								case ("voidgate"):
									site.parameters.put(KNOWN_SITE_ATTRS[x][1], attr.values.get(0)+"%");
									break;
								case ("lab"):
									site.parameters.put(KNOWN_SITE_ATTRS[x][1], "lab");
									break;
								case ("decunrest"):
									site.parameters.put(KNOWN_SITE_ATTRS[x][1], Integer.parseInt(attr.values.get(0)));
									break;
								case ("F"):
								case ("A"):
								case ("W"):
								case ("E"):
								case ("S"):
								case ("D"):
								case ("N"):
								case ("G"):
								case ("B"):
									for (int i = 0; i < attr.values.size(); i++) {
										boolean claimed = claimPosition >= 0 && attr.positions.get(i) > claimPosition;
										site.parameters.put(KNOWN_SITE_ATTRS[x][1] + (claimed ? "2" : ""), attr.values.get(i));
									}
									break;
								default:
									site.parameters.put(KNOWN_SITE_ATTRS[x][1], attr.values.get(0));
									for (int i = 1; i < attr.values.size(); i++) {
										site.parameters.put(KNOWN_SITE_ATTRS[x][1] + "_" + (i+1), attr.values.get(i));
									}
								}

							}
						}
					}
					if (!found) {
						site.parameters.put("\tUnknown Attribute<" + attr.attribute + ">", attr.values.get(0));							
						unknown.add(attr.attribute);
					}
				}
				
				// scales
				String[] scales = {"Turmoil", "Sloth", "Cold", "Death", "Misfortune", "Drain"};
				String[] opposite = {"Order", "Productivity", "Heat", "Growth", "Luck", "Magic"};
				String scalesValue[] = {"", ""};
				int index = 0;
				
				if (attributes.contains(new AttributeValue("6400"))) {
					AttributeValue attributeValue = attributes.get(attributes.indexOf(new AttributeValue("6400")));
					for (String vals : attributeValue.values) {
						scalesValue[index++] = opposite[Integer.parseInt(vals)] + "(max 1)";
					}
				}
				if (attributes.contains(new AttributeValue("6600"))) {
					AttributeValue attributeValue = attributes.get(attributes.indexOf(new AttributeValue("6600")));
					for (String vals : attributeValue.values) {
						scalesValue[index++] = opposite[Integer.parseInt(vals)] + "(max 2)";
					}
				}
				if (attributes.contains(new AttributeValue("6800"))) {
					AttributeValue attributeValue = attributes.get(attributes.indexOf(new AttributeValue("6800")));
					for (String vals : attributeValue.values) {
						scalesValue[index++] = opposite[Integer.parseInt(vals)] + "(max 3)";
					}
				}
				if (attributes.contains(new AttributeValue("6A00"))) {
					AttributeValue attributeValue = attributes.get(attributes.indexOf(new AttributeValue("6A00")));
					for (String vals : attributeValue.values) {
						scalesValue[index++] = opposite[Integer.parseInt(vals)] + "(max 4)";
					}
				}
				if (attributes.contains(new AttributeValue("6700"))) {
					AttributeValue attributeValue = attributes.get(attributes.indexOf(new AttributeValue("6700")));
					for (String vals : attributeValue.values) {
						scalesValue[index++] = scales[Integer.parseInt(vals)] + "(max 2)";
					}
				}

				if (attributes.contains(new AttributeValue("6900"))) {
					AttributeValue attributeValue = attributes.get(attributes.indexOf(new AttributeValue("6900")));
					for (String vals : attributeValue.values) {
						scalesValue[index++] = scales[Integer.parseInt(vals)] + "(max 3)";
					}
				}

				if (attributes.contains(new AttributeValue("6C00"))) {
					AttributeValue attributeValue = attributes.get(attributes.indexOf(new AttributeValue("6C00")));
					for (String vals : attributeValue.values) {
						scalesValue[index++] = opposite[Integer.parseInt(vals)] + "(max 5)";
					}
				}

				if (attributes.contains(new AttributeValue("7000"))) {
					AttributeValue attributeValue = attributes.get(attributes.indexOf(new AttributeValue("7000")));
					for (String vals : attributeValue.values) {
						scalesValue[index++] = opposite[Integer.parseInt(vals)] + "(max 7)";
					}
				}
				site.parameters.put("scale1", scalesValue[0]);
				site.parameters.put("scale2", scalesValue[1]);
				
				// rit/ritrng
				boolean[] boolPaths = {false, false, false, false, false, false, false, false, false};
				String[] boolPathsStr = {"F", "A", "W", "E", "S", "D", "N", "G", "B"};
				String value = "";
				if (attributes.contains(new AttributeValue("FA00"))) {
					AttributeValue attributeValue = attributes.get(attributes.indexOf(new AttributeValue("FA00")));
					value = attributeValue.values.get(0);
					boolPaths[0] = true;
				}
				if (attributes.contains(new AttributeValue("FB00"))) {
					AttributeValue attributeValue = attributes.get(attributes.indexOf(new AttributeValue("FB00")));
					value = attributeValue.values.get(0);
					boolPaths[1] = true;
				}
				if (attributes.contains(new AttributeValue("FC00"))) {
					AttributeValue attributeValue = attributes.get(attributes.indexOf(new AttributeValue("FC00")));
					value = attributeValue.values.get(0);
					boolPaths[2] = true;
				}
				if (attributes.contains(new AttributeValue("FD00"))) {
					AttributeValue attributeValue = attributes.get(attributes.indexOf(new AttributeValue("FD00")));
					value = attributeValue.values.get(0);
					boolPaths[3] = true;
				}
				if (attributes.contains(new AttributeValue("FE00"))) {
					AttributeValue attributeValue = attributes.get(attributes.indexOf(new AttributeValue("FE00")));
					value = attributeValue.values.get(0);
					boolPaths[4] = true;
				}
				if (attributes.contains(new AttributeValue("FF00"))) {
					AttributeValue attributeValue = attributes.get(attributes.indexOf(new AttributeValue("FF00")));
					value = attributeValue.values.get(0);
					boolPaths[5] = true;
				}
				if (attributes.contains(new AttributeValue("0001"))) {
					AttributeValue attributeValue = attributes.get(attributes.indexOf(new AttributeValue("0001")));
					value = attributeValue.values.get(0);
					boolPaths[6] = true;
				}
				if (attributes.contains(new AttributeValue("0101"))) {
					AttributeValue attributeValue = attributes.get(attributes.indexOf(new AttributeValue("0101")));
					value = attributeValue.values.get(0);
					boolPaths[7] = true;
				}
				if (attributes.contains(new AttributeValue("0201"))) {
					AttributeValue attributeValue = attributes.get(attributes.indexOf(new AttributeValue("0201")));
					value = attributeValue.values.get(0);
					boolPaths[8] = true;
				}
				if (attributes.contains(new AttributeValue("0301"))) {
					AttributeValue attributeValue = attributes.get(attributes.indexOf(new AttributeValue("0301")));
					value = attributeValue.values.get(0);
					boolPaths = new boolean[]{true, true, true, true, false, false, false, false, false};
				}
				if (attributes.contains(new AttributeValue("0401"))) {
					AttributeValue attributeValue = attributes.get(attributes.indexOf(new AttributeValue("0401")));
					value = attributeValue.values.get(0);
					boolPaths = new boolean[]{false, false, false, false, true, true, true, true, true};
				}
				if (attributes.contains(new AttributeValue("0501"))) {
					AttributeValue attributeValue = attributes.get(attributes.indexOf(new AttributeValue("0501")));
					value = attributeValue.values.get(0);
					boolPaths = new boolean[]{true, true, true, true, true, true, true, true, true};
				}
				StringBuffer rit = new StringBuffer();
				for (int x = 0; x < boolPaths.length; x++) {
					if (boolPaths[x]) {
						rit.append(boolPathsStr[x]);
					}
				}
				site.parameters.put("rit", rit.toString());
				site.parameters.put("ritrng", value);
				
				// summoning
				Summon summon = new Summon();
				updateSummon(attributes, "2602", 1, summon);
				updateSummon(attributes, "2702", 2, summon);
				updateSummon(attributes, "2802", 3, summon);
				updateSummon(attributes, "2902", 4, summon);
				updateSummon(attributes, "2A02", 5, summon);
				updateSummon(attributes, "2B02", 6, summon);
				updateSummon(attributes, "2C02", 7, summon);
				updateSummon(attributes, "2D02", 8, summon);
				updateSummon(attributes, "2E02", 9, summon);
				updateSummon(attributes, "2F02", 10, summon);
								
				if (summon.sum1 != null) {
					site.parameters.put("sum1", summon.sum1);
					site.parameters.put("n_sum1", summon.sum1count);
				}
				if (summon.sum2 != null) {
					site.parameters.put("sum2", summon.sum2);
					site.parameters.put("n_sum2", summon.sum2count);
				}
				if (summon.sum3 != null) {
					site.parameters.put("sum3", summon.sum3);
					site.parameters.put("n_sum3", summon.sum3count);
				}
				if (summon.sum4 != null) {
					site.parameters.put("sum4", summon.sum4);
					site.parameters.put("n_sum4", summon.sum4count);
				}

				if (rarity != 6) {
					siteList.add(site);
				}

				stream = new FileInputStream(EXE_NAME);		
				startIndex = startIndex + Starts.SITE_SIZE;
				stream.skip(startIndex);
				isr = new InputStreamReader(stream, "ISO-8859-1");
		        in = new BufferedReader(isr);

				rowNumber++;
			}
			in.close();
			stream.close();
			
			//make sure there's a place to put csv files
			CSVWriter.createCSVOutputDirectory();

			XSSFWorkbook wb = new XSSFWorkbook();
			FileOutputStream fos = CSVWriter.getFOS("MagicSites", SSType.XLSX);
			BufferedWriter   csv = CSVWriter.getBFW("MagicSites", SSType.CSV);
			XSSFSheet sheet = wb.createSheet();

			int rowNum = 0;
			for (Site site : siteList) {
				if (rowNum == 0) {
					XSSFRow row = sheet.createRow(rowNum);
					for (int i = 0; i < site_columns.length; i++) {
						row.getCell(i, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK).setCellValue(site_columns[i]);
					}
					rowNum++;
				}
				XSSFRow row = sheet.createRow(rowNum);
				for (int i = 0; i < site_columns.length; i++) {
					Object object = site.parameters.get(site_columns[i]);
					if (object != null) {
						row.getCell(i, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK).setCellValue(object.toString());
					}
				}
				
				dumpTextFile(site, writer);
				rowNum++;
			}
			
			dumpUnknown(unknown, writerUnknown);

			writer.close();
			writerUnknown.close();
			
			wb.write(fos);
			fos.close();
			CSVWriter.writeSimpleCSV(sheet, csv, Delimiter.TAB);
			csv.close();
			wb.close();
			
		} catch (FileNotFoundException e) {
			e.printStackTrace();
		} catch (IOException e) {
			e.printStackTrace();
		} finally {
			if (stream != null) {
				try {
					stream.close();
				} catch (IOException e) {
					e.printStackTrace();
				}
			}
		}
	}
	
	private static void updateSummon(List<AttributeValue> attributes, String id, int count, Summon summon) {
		if (attributes.contains(new AttributeValue(id))) {
			AttributeValue attributeValue = attributes.get(attributes.indexOf(new AttributeValue(id)));
			for (String val : attributeValue.values) {
				if (summon.sum1 == null) {
					summon.sum1 = val;
					summon.sum1count = count;
				} else if (summon.sum2 == null) {
					summon.sum2 = val;
					summon.sum2count = count;
				} else if (summon.sum3 == null) {
					summon.sum3 = val;
					summon.sum3count = count;
				} else if (summon.sum4 == null) {
					summon.sum4 = val;
					summon.sum4count = count;
				}
			}
		}

	}
	
	private static void dumpTextFile(Site site, BufferedWriter writer) throws IOException {
		Object name = site.parameters.get("name");
		Object id = site.parameters.get("id");
		writer.write(name.toString() + "(" + id + ")");
		writer.newLine();
		for (Map.Entry<String, Object> entry : site.parameters.entrySet()) {
			if (!entry.getKey().equals("name") && !entry.getKey().equals("id") && entry.getValue() != null && !entry.getValue().equals("")) {
				writer.write("\t" + entry.getKey() + ": " + entry.getValue());
				writer.newLine();
			}
		}
		writer.newLine();
	}

	private static class Site {
		Map<String, Object> parameters;
	}
	
	private static class Summon {
		String sum1 = null;
		int sum1count = 0;
		String sum2 = null;
		int sum2count = 0;
		String sum3 = null;
		int sum3count = 0;
		String sum4 = null;
		int sum4count = 0;
	}

}
