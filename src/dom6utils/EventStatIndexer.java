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
import java.io.File;
import java.io.FileInputStream;
import java.io.FileNotFoundException;
import java.io.FileOutputStream;
import java.io.FileReader;
import java.io.IOException;
import java.io.InputStreamReader;
import java.io.Reader;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.HashMap;
import java.util.HashSet;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.StringTokenizer;

import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.xssf.usermodel.XSSFRow;
import org.apache.poi.xssf.usermodel.XSSFSheet;
import org.apache.poi.xssf.usermodel.XSSFWorkbook;

import dom6utils.CSVWriter.Delimiter;
import dom6utils.CSVWriter.SSType;

public class EventStatIndexer extends AbstractStatIndexer {
	public static String[] event_columns = {"id", "name", "rarity", "description", "requirements",  "effects", "end"};

	static class Event {
		String description;
		int rarity;
		int id;
		List<AttributeValue> requirements;
		List<AttributeValue> effects;
	}
	
//	0x6A00		This nation must be present		#req_nation	(Value is nation number)
//	0x4100		Maximum population			#req_maxpop 	(Value is Dekapop)
//	0x3900		Max times can occur			#req_unique		(Value is numbr of times)
//	0xDD00		Target performing order 		#req_targorder  (Value is order)
//	0xDE00		Target must have at least 1 in this path #req_targpath1 (Value is magic path)
//	0xDF00		Target must have at least 2 in this path #req_targpath2 (Value is magic path)
//	0xE100		Target must have at least 3 in this path #req_targpath3 (Value is magic path)
//	0xE200		Target must have at least 4 in this path #req_targpath4 (Value is magic path)
//	0x5300		Requires Enchantment Active 		#req_ench	(Value is Enchantment)
//	0xE800		Target must be carrying gems		No command	(Value is gem type)
//	0x6E00		Next event occurs after X months	#delay		(Value is number of months)
//	0x6F00		Next event occurs after X months(+/- 25%) #delay25	(Value is nr of months)
//	0x7000		Next event occurs after X months(+/- 50%) #delay50	(Value is nr of months)
//	0x7500		Target gains a Horror Mark		#gainmark
//	0x8900		Chance next delay event will be skipped #delayskip	(Value is percentage)
//	0x8500		Open Arena for participants		#arena
//	0x8600		Arena occurs				#resolvearena1
//	0x8700		Peoples Arena occurs			#resolvearena2
//	
//	For reference when reading req_targorder the following correspond with the Event Chain commands:
//
//		100 Investigate
//		101 Continue
//		102 Accept
//		103 Decline
//		104 Withdraw
//		105 Attack
//		106 Subterfuge
//		107 Magic
	

	static String[][] requirementMapping = {
		{"0100", "lab"},
		{"0200", "minpop"},
		{"0300", "coast"},
		{"0400", "temple"},
		{"0500", "land"},
		{"0600", "minunrest"},
		{"0700", "maxunrest"},
		{"0800", "mintroops"},
		{"0900", "maxtroops"},
		{"0A00", "gem"},
		{"0B00", "commander"},
		{"0C00", "dominion"},
		{"0D00", "mountain"},
		{"0E00", "forest"},
		{"0F00", "farm"},
		{"1000", "maxdominion"},
		{"1100", "nativesoil"},
		{"1200", "nation"},
		{"1300", "mydominion"},
		{"1400", "turn"},
		{"1500", "fullowner"},
		{"1600", "siege"},
		{"1700", "notnation"},
		{"1800", "nonation"},
		{"1900", "swamp"},
		{"1A00", "waste"},
		{"1B00", "season"},
		{"1C00", "noseason"},
		{"1D00", "freesites"},
		{"1E00", "freshwater"},
		{"1F00", "era"},
		{"2000", "noera"},
		{"2100", "nositenbr"},
		{"2200", "humanoidres"},
		{"2300", "researcher"},
		{"2400", "owncapital"},
		{"2500", "capital"},
		{"2700", "pathfire"},
		{"2800", "pathair"},
		{"2900", "pathwater"},
		{"2A00", "pathearth"},
		{"2B00", "pathastral"},
		{"2C00", "pathdeath"},
		{"2D00", "pathnature"},
		{"2E00", "pathglamour"},
		{"2F00", "pathblood"},
		{"3000", "pathholy"},
		{"3100", "foundsite"},
		{"3200", "hiddensite"},
		{"3300", "site"},
		{"3400", "nearbysite"},
		{"3600", "mindef"},
		{"3700", "maxdef"},
		{"3800", "poptype"},
		{"3900", "unique"},
		{"3A00", "uniquegroup"},
		{"3B00", "code"},
		{"3C00", "nomonster"},
		{"3D00", "monster"},
		{"3E00", "claimedthrone"},
		{"3F00", "unclaimedthrone"},
		{"4000", "pop0ok"},
		{"4100", "maxpop"},
		{"4200", "cave"},
		{"4300", "anycode"},
		{"4400", "nearbycode"},
		{"4500", "fornation"},
		{"4600", "story"},
		{"4700", "indepok"},
		{"4800", "preach"},
		{"4900", "nopathfire"},
		{"4A00", "nopathair"},
		{"4B00", "nopathwater"},
		{"4C00", "nopathearth"},
		{"4D00", "nopathastral"},
		{"4E00", "nopathdeath"},
		{"4F00", "nopathnature"},
		{"5000", "nopathglamour"},
		{"5100", "nopathblood"},
		{"5200", "nopathholy"},
		{"5300", "nopathall"},
		{"5500", "nearowncode"},
		{"5600", "permonth"},
		{"5700", "myench"},
		{"5800", "friendlyench"},
		{"5900", "hostileench"},
		{"5A00", "enchdom"},
		{"5B00", "gold"},
		{"5C00", "notcode"},
		{"5F00", "enchtarget"},
		{"6000", "unclaimedthronesite"},
		{"6100", "mnr"},
		{"6200", "2monsters"},
		{"6300", "cataclysmturn"},
		{"6400", "nomnr"},
		{"6500", "month"},
		{"6600", "5monsters"},
		{"6700", "fort"},
		{"6800", "notanycode"},
		{"6900", "deadmnr"},
		{"6A00", "notforally"},
		{"6B00", "domowner"},
		{"6C00", "domchance"},
		{"6D00", "pregame"},
		{"7100", "thronesite"},
		{"7200", "playerturn"},
		{"7300", "unitrecruit"},
		{"7500", "godalive"},
		{"7600", "worldunitrare"},
		{"7700", "godismnr"},
		{"7900", "godawake"},
		{"7A00", "godisnotmnr"},
		{"7B00", "mincorpses"},
		{"7C00", "maxcorpses"},
		{"7D00", "worlditem"},
		{"7E00", "noworlditem"},
		{"7F00", "ench"},
		{"8000", "noench"},
		{"8100", "maxturn"},
		{"8500", "orpathearth"},
		{"8900", "orpathglamour"},
		{"8C00", "default"},
		{"9600", "rare"},
		{"9800", "luckrare"},
		{"9900", "turnrare"},
		{"9B00", "dominionrare"},
		{"9C00", "voidok"},
		{"9D00", "void"},
		{"9E00", "nearbycapital"},
		{"9F00", "nearbythrone"},
		{"A000", "ai"},
		{"A100", "varpos"},
		{"A200", "varzero"},
		{"A300", "varone"},
		{"A400", "varneg"},
		{"A500", "enchnearby"},
		{"A600", "plane"},
		{"A700", "pretismnr"},
		{"A800", "pretawake"},
		{"A900", "notpoptype"},
		{"AA00", "kelp"},
		{"AB00", "gorge"},
		{"AC00", "deepsea"},
		{"AD00", "caveforest"},
		{"AE00", "crystal"},
		{"AF00", "drip"},
		{"B000", "minglobals"},
		{"B100", "maxglobals"},
		{"B200", "fortid"},
		{"B300", "school"},
		{"B400", "minresearch"},
		{"B600", "path"},
		{"B700", "pathgems"},
		{"B800", "realmnr"},
		{"B900", "norealmnr"},
		{"BA00", "mnrbs"},
		{"BB00", "monsterbs"},
		{"BC00", "provnbr"},
		{"C800", "chaos"},
		{"C900", "lazy"},
		{"CA00", "cold"},
		{"CB00", "death"},
		{"CC00", "unluck"},
		{"CD00", "unmagic"},
		{"D200", "order"},
		{"D300", "prod"},
		{"D400", "heat"},
		{"D500", "growth"},
		{"D600", "luck"},
		{"D700", "magic"},
		{"DC00", "targmnr"},
		{"DD00", "targorder"},
		{"DE00", "targpath1"},
		{"DF00", "targpath2"},
		{"E000", "targpath3"},
		{"E100", "targpath4"},
		{"E200", "targgod"},
		{"E300", "targhumanoid"},
		{"E400", "targmale"},
		{"E500", "targaff"},
		{"E600", "targitem"},
		{"E700", "targsneaking"},
		{"E800", "targmanygems"},
		{"E900", "targsight"},
		{"EA00", "targundead"},
		{"EB00", "targdemon"},
		{"EC00", "targanimal"},
		{"ED00", "targinanimate"},
		{"EE00", "targmindless"},
		{"EF00", "targimmobile"},
		{"F000", "targmagicbeing"},
		{"F100", "targowner"},
		{"F200", "targforeignok"},
		{"F300", "targnoitem"},
		{"F400", "targfreeitemslot"},
		{"F500", "targminmorale"},
		{"F600", "targmaxmorale"},
		{"F700", "targnomnr"},
		{"F800", "targprophet"},
		{"F900", "targnoaff"},
		{"FA00", "targnoorder"},
		{"FB00", "targminsize"},
		{"FC00", "targmaxsize"},
		{"FD00", "targnotowner"},
		{"FE00", "targnotally"},
		{"FF00", "targally"},
		{"0001", "targnopath1"},
		{"0101", "targnopath2"},
		{"0201", "targnopath3"},
		{"0301", "targnopath4"},
		{"0501", "targinsane"},
		{"0601", "targseductions"},
		{"0701", "targminkills"},
		{"0901", "targhorrormark"},
		{"0A01", "targrealmnr"},
		{"0B01", "targnorealmnr"},
	};
	
	static String[] requirementToUnit = {
		//"monster", 
		//"nomonster", 
	};

	
	static String[][] effectMapping = {
		{"0100", "nation"},
		{"0200", "assassin"},
		{"0300", "assfollower1"},
		{"0400", "assfollower2"},
		{"0500", "assfollower3"},
		{"0600", "assfollower1d3"},
		{"0700", "killpop"},
		{"0800", "landgold"},
		{"0900", "landprod"},
		{"0A00", "kill"},
		{"0B00", "emigration"},
		{"0C00", "unrest"},
		{"0D00", "lab"},
		{"0E00", "1d3vis"},
		{"0F00", "1d6vis"},
		{"1000", "2d4vis"},
		{"1100", "2d6vis"},
		{"1200", "3d6vis"},
		{"1300", "4d6vis"},
		{"1400", "allvis"},
		{"1900", "force1d3vis"},
		{"1A00", "force1d6vis"},
		{"1B00", "force2d4vis"},
		{"1C00", "force2d6vis"},
		{"1D00", "force3d6vis"},
		{"1E00", "force4d6vis"},
		{"2700", "assassinationbattle"},
		{"2800", "id"},
		{"2900", "magicitem"},
		{"2A00", "gold"},
		{"2B00", "newdom"},
		{"2C00", "addequip"},
		{"2D00", "fort"},
		{"2E00", "gemlosssmall"},
		{"2F00", "gemloss"},
		{"3000", "gemlosslarge"},
		{"3100", "gemloss1d6"},
		{"3200", "defence"},
		{"3300", "temple"},
		{"3400", "revolt"},
		{"3600", "incscale"},
		{"3700", "incscale2"},
		{"3800", "incscale3"},
		{"3900", "decscale"},
		{"3A00", "decscale2"},
		{"3B00", "decscale3"},
		{"3C00", "visitors"},
		{"3D00", "curse"},
		{"3E00", "disease"},
		{"3F00", "killmon"},
		{"4000", "incdom"},
		{"4100", "addsite"},
		{"4200", "hiddensite"},
		{"4300", "stealthcom"},
		{"4400", "killcom"},
		{"4500", "worldunrest"},
		{"4700", "worldincscale"},
		{"4800", "worldincscale2"},
		{"4900", "worldincscale3"},
		{"4A00", "worlddecscale"},
		{"4B00", "worlddecscale2"},
		{"4C00", "worlddecscale3"},
		{"4D00", "researchaff"},
		{"4E00", "taxboost"},
		{"4F00", "worldritrebate"},
		{"5000", "worldincdom"},
		{"5100", "incpop"},
		{"5200", "revealsite"},
		{"5300", "fireboost"},
		{"5400", "airboost"},
		{"5500", "waterboost"},
		{"5600", "earthboost"},
		{"5700", "astralboost"},
		{"5800", "deathboost"},
		{"5900", "natureboost"},
		{"5A00", "glamourboost"},
		{"5B00", "bloodboost"},
		{"5C00", "holyboost"},
		{"5D00", "code"},
		{"5E00", "code2"},
		{"5F00", "strikeunits"},
		{"6000", "revealprov"},
		{"6100", "linger"},
		{"6200", "worlddarkness"},
		{"6300", "worldcurse"},
		{"6400", "worlddisease"},
		{"6500", "worldmark"},
		{"6600", "worldheal"},
		{"6700", "worldage"},
		{"6900", "resetcode"},
		{"6A00", "pathboost"},
		{"6B00", "flagland"},
		{"6C00", "gainaff"},
		{"6D00", "banished"},
		{"6E00", "delay"},
		{"6F00", "delay25"},
		{"7000", "delay50"},
		{"7100", "notext"},
		{"7200", "nolog"},
		{"7300", "purgecalendar"},
		{"7400", "purgedelayed"},
		{"7500", "gainmark"},
		{"7600", "order"},
		{"7700", "tempunits"},
		{"7800", "nationench"},
		{"7900", "removesite"},
		{"7A00", "transform"},
		{"7B00", "forcetransform"},
		{"7C00", "exactgold"},
		{"7D00", "remount"},
		{"8000", "cleartarg"},
		{"8100", "claimthrone"},
		{"8200", "poison"},
		{"8300", "xp"},
		{"8400", "kill2d6mon"},
		{"8500", "arena"},
		{"8600", "arena2"},
		{"8700", "resolvearena1"},
		{"8800", "resolvearena2"},
		{"8900", "delayskip"},
		{"8A00", "extramsg"},
		{"8B00", "assowner"},
		{"8C00", "eventnation"},
		{"8D00", "codedelay"},
		{"8E00", "codedelay2"},
		{"8F00", "resetcodedelay"},
		{"9000", "resetcodedelay2"},
		{"9100", "worldstorm"},
		{"9200", "setxp"},
		{"9300", "setpoptype"},
		{"9500", "header"},
		{"9600", "com"},
		{"9700", "2com"},
		{"9800", "4com"},
		{"9900", "5com"},
		{"9A00", "bodyguard"},
		{"9B00", "1unit"},
		{"9C00", "1d3units"},
		{"9D00", "2d3units"},
		{"9E00", "3d3units"},
		{"9F00", "4d3units"},
		{"A000", "1d6units"},
		{"A100", "2d6units"},
		{"A200", "3d6units"},
		{"A300", "4d6units"},
		{"A400", "5d6units"},
		{"A500", "6d6units"},
		{"A600", "7d6units"},
		{"A700", "8d6units"},
		{"A800", "9d6units"},
		{"A900", "10d6units"},
		{"AA00", "11d6units"},
		{"AB00", "12d6units"},
		{"AC00", "13d6units"},
		{"AD00", "14d6units"},
		{"AE00", "15d6units"},
		{"AF00", "16d6units"},
		{"B100", "18d6units"},
		{"B300", "20d6units"},
		{"B700", "24d6units"},
		{"BE00", "gold150"},
		{"BF00", "globslots"},
		{"C000", "inccorpses"},
		{"C100", "nextchance"},
		{"C200", "sinkprovince"},
		{"C300", "addgeo"},
		{"C400", "clearvar"},
		{"C500", "incvar"},
		{"C600", "decvar"},
		{"C700", "invvar"},
		{"C800", "togglevar"},
		{"C900", "killtarg"},
		{"CA00", "maybeaddsite"},
		{"CB00", "addascension"},
		{"CC00", "minascension"},
		{"CD00", "forcegold"},
		{"CE00", "forceexactgold"},
		{"CF00", "remgeo"},
		{"D000", "healaff"},
		{"D100", "addseductions"},
		{"D300", "dec10var"},
		{"D400", "inc10var"},
		{"D500", "dispglobals"},
		{"D600", "assownerench"},
		{"D700", "maybehiddensite"},
		{"D800", "var0units"},
		{"D900", "healaffmount"},
		{"DA00", "gainaffmount"},
		{"DB00", "newnbor"},
		{"DC00", "remnbor"},
	};
	
	static String[] effectToUnit = {
//		"1d3units", 
//		"1d6units", 
//		"2d6units", 
//		"3d6units", 
//		"4d6units", 
//		"5d6units", 
//		"6d6units", 
//		"7d6units", 
//		"8d6units", 
//		"9d6units", 
//		"10d6units", 
//		"11d6units", 
//		"12d6units", 
//		"13d6units", 
//		"14d6units", 
//		"15d6units", 
//		"16d6units", 
//		"1com", 
//		"2com", 
//		"3com", 
//		"4com", 
//		"1unit", 
		//"killmon", 
		//"killcom", 
//		"stealthcom", 
		//"assassin", 
//		"fireboost", 
//		"airboost", 
//		"waterboost", 
//		"earthboost", 
//		"astralboost", 
//		"deathboost", 
//		"natureboost", 
//		"bloodboost", 
//		"holyboost", 
	};

	static String[] effectToGem = {
		"1d3vis", 
		"1d6vis",
		"2d4vis",
		"2d6vis",
		"3d6vis",
		"4d6vis",
		"force1d3vis",
		"force1d6vis",
		"force2d4vis",
		"force2d6vis",
		"force3d6vis",
		"force4d6vis",
		"gemloss",
		"gemlosssmall",
		"gemlosslarge",
		"gemloss1d6",
	};

	static String[] effectToScale = {
		"incscale", 
		"incscale2", 
		"incscale3", 
		"decscale", 
		"decscale2", 
		"decscale3", 
		"worldincscale", 
		"worldincscale2", 
		"worldincscale3", 
		"worlddecscale", 
		"worlddecscale2", 
		"worlddecscale3", 
	};
	
	static Set<String> effectToUnitSet = new HashSet<String>();
	static Set<String> requirementToUnitSet = new HashSet<String>();
	static Set<String> effectToGemSet = new HashSet<String>();
	static Set<String> effectToScaleSet = new HashSet<String>();
	
	static Map<String, String> unitMap = new HashMap<String, String>();
	static Map<String, String> gemMap = new HashMap<String, String>();
	static Map<String, String> scaleMap = new HashMap<String, String>();

	private static String joinPairs(List<AttributeValue> pairs) {
		int count = 0;
		for (AttributeValue pair : pairs) {
			count += pair.values.size();
		}
		String[] parts = new String[count];
		for (AttributeValue pair : pairs) {
			for (int i = 0; i < pair.values.size(); i++) {
				parts[pair.positions.get(i)] = pair.attribute + " " + pair.values.get(i);
			}
		}
		return String.join("|", parts);
	}

	private static String translateRequirements(String value) {
		for (String[]pair : requirementMapping) {
			if (pair[0].equalsIgnoreCase(value)) {
				return pair[1];
			}
		}
		return value;
	}
	
	private static String translateEffects(String value) {
		for (String[]pair : effectMapping) {
			if (pair[0].equalsIgnoreCase(value)) {
				return pair[1];
			}
		}
		return value;
	}
	
	public static void main(String[] args) {
		run();
	}
	
	public static void run() {
		effectToUnitSet.addAll(Arrays.asList(effectToUnit));
		requirementToUnitSet.addAll(Arrays.asList(requirementToUnit));
		effectToGemSet.addAll(Arrays.asList(effectToGem));
		effectToScaleSet.addAll(Arrays.asList(effectToScale));
		FileInputStream stream = null;
		try {
			File file = new File("units.txt");
			FileReader fileReader = new FileReader(file);
			BufferedReader bufferedReader = new BufferedReader(fileReader);
			String line;
			while ((line = bufferedReader.readLine()) != null) {
				StringTokenizer tok = new StringTokenizer(line, "\t");
				String key = tok.nextToken();
				String value = tok.nextToken();
				if (!key.equals("1")) {
					unitMap.put(key, value);
				}
			}
			fileReader.close();
			
			gemMap.put("0", "F");
			gemMap.put("1", "A");
			gemMap.put("2", "W");
			gemMap.put("3", "E");
			gemMap.put("4", "S");
			gemMap.put("5", "D");
			gemMap.put("6", "N");
			gemMap.put("7", "G");
			gemMap.put("8", "B");
			gemMap.put("-1", "Random");
			gemMap.put("50", "Random");
			gemMap.put("51", "Elemental");
			gemMap.put("52", "Sorcery");
			gemMap.put("53", "All");
			gemMap.put("56", "All but blood");
			
			scaleMap.put("0", "Turmoil");
			scaleMap.put("1", "Sloth");
			scaleMap.put("2", "Cold");
			scaleMap.put("3", "Death");
			scaleMap.put("4", "Misfortune");
			scaleMap.put("5", "Drain");

	        List<Event> events = new ArrayList<Event>();

			stream = new FileInputStream(EXE_NAME);			
			stream.skip(Starts.EVENT);
			long startIndex = Starts.EVENT;
				
			// Name
			InputStreamReader isr = new InputStreamReader(stream, "ISO-8859-1");
			Reader in = new BufferedReader(isr);
			int ch;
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

				Event event = new Event();
				event.description = name.toString();
				
				int tmp = getBytes2(startIndex + 2400l);
				if (tmp > 100) {
					tmp = tmp - 256;
				}
				event.rarity = tmp;

				event.requirements = getAttributes(startIndex + Starts.EVENT_REQUIREMENT_OFFSET);
				for (AttributeValue val : event.requirements) {
					val.attribute = translateRequirements(val.attribute);
				}
				event.effects = getAttributes(startIndex + Starts.EVENT_EFFECT_OFFSET);
				for (AttributeValue val : event.effects) {
					val.attribute = translateEffects(val.attribute);
					for (int i = 0; i < val.values.size(); i++) {
						if (effectToUnitSet.contains(val.attribute)) {
							val.values.set(i, unitMap.get(val.values.get(i)) != null ? unitMap.get(val.values.get(i)) : val.values.get(i));
						} else if (effectToGemSet.contains(val.attribute)) {
							val.values.set(i, gemMap.get(val.values.get(i)) != null ? gemMap.get(val.values.get(i)) : val.values.get(i));
						} else if (effectToScaleSet.contains(val.attribute)) {
							val.values.set(i, scaleMap.get(val.values.get(i)) != null ? scaleMap.get(val.values.get(i)) : val.values.get(i));
						}
					}

				}
				
				events.add(event);

				stream = new FileInputStream(EXE_NAME);		
				startIndex = startIndex + Starts.EVENT_SIZE;
				stream.skip(startIndex);
				isr = new InputStreamReader(stream, "ISO-8859-1");
				in = new BufferedReader(isr);
			}
			in.close();
			stream.close();
				
			//make sure there's a place to put csv files
			CSVWriter.createCSVOutputDirectory();
			
			XSSFWorkbook wb = new XSSFWorkbook();
			FileOutputStream fos = CSVWriter.getFOS("events", SSType.XLSX);
			BufferedWriter   csv = CSVWriter.getBFW("events", SSType.CSV);
			XSSFSheet sheet = wb.createSheet();
			
			int rowNum = 0;
			for (Event event : events) {
				// Event
				if (rowNum == 0) {
					XSSFRow row = sheet.createRow(rowNum);
					for (int i = 0; i < event_columns.length; i++) {
						row.getCell(i, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK).setCellValue(event_columns[i]);
					}
					rowNum++;
				}
				XSSFRow row = sheet.createRow(rowNum);
				
				row.getCell(0, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK).setCellValue(rowNum-1);
				row.getCell(1, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK).setCellValue(event.description.substring(0, Math.min(event.description.length(), 30)));
				row.getCell(2, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK).setCellValue(event.rarity);
				row.getCell(3, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK).setCellValue(event.description);

				row.getCell(4, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK).setCellValue(joinPairs(event.requirements));
				row.getCell(5, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK).setCellValue(joinPairs(event.effects));

				rowNum++;
			}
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

}
