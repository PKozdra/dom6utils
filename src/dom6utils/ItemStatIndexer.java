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

public class ItemStatIndexer extends AbstractStatIndexer {
	public static String[] items_columns = {"id", "name", "type", "constlevel", "mainpath", "mainlevel", "secondarypath", "secondarylevel", "weapon", "armor", 
			"shockres", "fireres", "coldres", "poisonres", "acidres", "darkvision", "airshield", "limitedregeneration", "woundfend", "fixforgebonus", "autodishealer", "healer", 
			"alchemy", "hp", "protf", "mr", "morale", "str", "att", "def", "prec", "mapspeed", "reinvigoration", "pen", "spy", 
			"stealthboost", "forestsurv", "mountsurv", "wastesurv", "swampsurv", "fly", "float", "sailingshipsize", "sailingmaxunitsize", "waterbreathing", "giftofwater", "airbr", 
			"flytr", "quickness", "ethereal", "trample", "bless", "luck", "foolsluck", "barkskin", "stoneskin", "ironskin", "curse", "disease", "cursed", "tainted", "command", "undcommand", "magiccommand", "inspirational", 
			"fear", "awe", "animalawe", "xpgain", "heat", "gold", "F", "A", "W", "E", "S", "D", "N", "G", "B", "H", "firerange", "airrange", 
			"waterrange", "earthrange", "astralrange", "deathrange", "naturerange", "glamourrange", "bloodrange", "tmpfiregems", "tmpairgems", "tmpwatergems", "tmpearthgems", 
			"tmpastralgems", "tmpdeathgems", "tmpnaturegems", "tmpglamourgems", "gf", "ga", "gw", "ge", "gs", "gd", "gn", "gg", "gb", "berserk", "autoberserk", "fireshield", 
			"iceprot", "pillagebonus", "patrolbonus", "supplybonus", "researchbonus", 
			"heretic", "douse", "crossbreeder", "ivylord", "startbattlespell", "autocombatspell", 
			"spell", "summon1", "regeneration", 
			"restricted1", "restricted2", "restricted3", "restricted4", "restricted5", "restricted6", "yearaging", "corpselord", "lictorlord", "adeptsacr", 
			"mastersmith", "eyeloss", "falsearmy", "defender", "cannotwear", "reanimH", "reanimD", "dragonlord", "patience", "batstartsum1", 
			"crown", "twistfate", "nationrebate1", "nationrebate2", "mason", "itemcost1", "itemcost2", "blesssacredonly", "returning",
			"warning", "noaging",
			"transformwearer", "feeblemindprovince", "supayasummonbonus", "curseattacker", "seduce", "bearergainsinsanity", "bearergainsinsanitypermonth", "infernoret",
			"kokytosret", "wintermove", "unhindered", "floating", "spiritsight", "invisible", "autodisgrinder", "noagingland",
			"fastcast", "petrification", "xpgainpermonth", "extralife", "stormpower", "batstartsum2", "batstartsum3", "batstartsum5d6",
			"inspiringres", "damagerev", "autocompete", "inquisitor", "assassin", "incscale", "coldaura", "flyingmaxtotalsize",
			"flyingmapmove", "maxdeadhp", "swift", "taskmaster", "leper", "siegebonus", "invulnerable", "horrormarkattacker", "entangle", "minsize",
			"maxsize", "minstrtoequip", "minhandstoequip", "deathgemonkill", "deathexplosion", "chanceofattackbyknights", "singleuse", "spreaddom",
			"foolscouts", "monstermustbepresent", "deathbanish", "onlyuseablebyfliersormounted", "masterrit", "overcharged",
			"eatforyouth", "startitem", "swimming", "localsun", "poisonarmor", "curserandomunits", "voidbanishchance", "voidret", "stormimmune", "farsail", 
			"lesserhorrorattackchance", "islance", "proudsteed", "comslave", "nofind", "chestwound", "feeblemind", "enlargement", "limitedenlargement", "antimagic", "soulvortex", 
			"falseregen", "truesight", "falsesupply", "bestowtomount", "extraarms", "nomounted", "noinanim", "nightmareaura", "sleepres", 
			"glamourmanip", "nomindless", "noforgebonus", "magerestriction", "danceweapon", "dancenratt", "strrequired", "beauty", "scalewalls", 
			"onlysleepers", "reconst", "blur", "fireelementals", "airelementals", "waterelementals", "earthelementals", "heavyitem", "dreamenhancer", "summoner1d6", "summoner2d6", "unseen", "elementgems", "pairedartifact", "nobadevents", "homesick", "champprize", "sleepaura", "battlesum1", "battlesum2", "battlesum3", "battlesum4", "battlesum5", "battlesumwarm", "battlesum1d2", "battlesum1d3", "batstartsum1d6", "restricteditem", "meleeguardian", "roundeffect", "roundeffectarea", "domestrbonus", "extrabodyguards", "autobless", "corpsehealer", "unique", "loseeye", "reqeyes", "flagstomount", 
			"sneakunit", "dancespr", "dancenof", "dancesize", "autospellrepeat", "taxcollector", "autohealer", "cold", "itemdrawsize", 
			"nationrebate3", "nationrebate4", "onlymounted", "onlyundead", "onlyimmobile", "onlydemon", "onlycoldblood", "onlyinanim", "onlyfemale", "countsasfemale", "neverblind", "itemspellreqpath", "attackbymonster", "jinnlamp", "stackduplicates", "bers", "slashres", "bluntres", "pierceres", "run", "mute", "crippled", "nhwound", "end"};																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																																				


	private static String[][] REQUIRED_TYPES = {
			{"2", "onlymounted"},
			{"32", "onlyundead"},
			{"16384", "onlyimmobile"},
			{"1048576", "onlydemon"},
			{"536870912", "onlycoldblood"},
			{"1073741824", "onlyinanim"},
			{"2147483648", "onlyfemale"}
	};

	private static String[][] KNOWN_ITEM_ATTRS = {
			{"D400", "healer"},
			{"8C02", "fireshield"},
			{"5104", "comslave"},
			{"7104", "xpgain"},
			{"3F00", "elementgems"},
			{"D000", "airshield"},
			{"D600", "spy"},
			{"E300", "pairedartifact"},
			{"EB00", "nobadevents"},
			{"FD00", "homesick"},
			{"0301", "champprize"},
			{"3201", "sleepaura"},
			{"8B01", "battlesum1"},
			{"8C01", "battlesum2"},
			{"8D01", "battlesum3"},
			{"8E01", "battlesum4"},
			{"8F01", "battlesum5"},
			{"8A01", "battlesumwarm"},
			{"9101", "battlesum1d2"},
			{"9201", "battlesum1d3"},
			{"B901", "batstartsum1d6"},
			{"E701", "restricteditem"},
			{"1A04", "meleeguardian"},
			{"1C04", "roundeffect"},
			{"1D04", "roundeffectarea"},
			{"1F04", "domestrbonus"},
			{"2404", "extrabodyguards"},
			{"4C04", "autobless"},
			{"6B04", "corpsehealer"},
			{"7B05", "unique"},
			{"8205", "loseeye"},
			{"8805", "reqeyes"},
			{"9C05", "flagstomount"},
			{"9E05", "islance"},
			{"9A05", "itemdrawsize"},
			{"9D05", "bestowtomount"},
			{"9805", "extraarms"},
			{"8905", "typeres"},
			{"8A05", "typereq"},
			{"6304", "nightmareaura"},
			{"4004", "sleepres"},
			{"0E04", "glamourmanip"},
			{"8D05", "nomindless"},
			{"6904", "autoberserk"},
			{"2804", "damagerev"},
			{"8C05", "magerestriction"},
			{"1004", "danceweapon"},
			{"1104", "dancenratt"},
			{"1204", "dancespr"},
			{"1304", "dancenof"},
			{"1404", "dancesize"},
			{"2304", "warning"},
			{"8605", "strrequired"},
			{"DA00", "beauty"},
			{"E301", "scalewalls"},
			{"8E05", "onlysleepers"},
			{"2D04", "reconst"},
			
			{"C600", "fireres"},
			{"C900", "coldres"},
			{"C800", "poisonres"},
			{"C700", "shockres"},
			{"9D00", "command"},
			{"2204", "str"},
			{"C501", "fixforgebonus"},
			{"9E00", "magiccommand"},
			{"9F00", "undcommand"},
			{"7001", "inspirational"},
			{"3401", "morale"},
			{"A200", "pen"},
			{"8300", "pillagebonus"},
			{"B700", "fear"},
			{"A100", "mr"},
			{"0601", "tainted"},
			{"7500", "reinvigoration"},
			{"6900", "awe"},
			{"8500", "autospellrepeat"},
			{"0A00", "F"},
			{"0B00", "A"},
			{"0C00", "W"},
			{"0D00", "E"},
			{"0E00", "S"},
			{"0F00", "D"},
			{"1000", "N"},
			{"1100", "G"},
			{"1200", "B"},
			{"1300", "H"},
			{"1400", "elemental"},
			{"1500", "sorcery"},
			{"1600", "all"},
			{"1700", "elementrange"},
			{"1800", "sorceryrange"},
			{"1900", "allrange"},
			{"2800", "firerange"},
			{"2900", "airrange"},
			{"2A00", "waterrange"},
			{"2B00", "earthrange"},
			{"2C00", "astralrange"},
			{"2D00", "deathrange"},
			{"2E00", "naturerange"},
			{"2F00", "glamourrange"},
			{"3000", "bloodrange"},
			{"1901", "darkvision"},
			{"CE01", "limitedregeneration"},
			{"2904", "regeneration"},
			{"6E00", "waterbreathing"},
			{"8601", "stealthboost"},
			{"6C00", "sneakunit"},
			{"2104", "att"},
			{"7901", "def"},
			{"9601", "woundfend"},
			{"1601", "restricted#"},
			{"BE00", "berserk"},
			{"2F01", "yearaging"},
			{"6500", "ivylord"},
			{"A501", "mountsurv"},
			{"A601", "forestsurv"},
			{"A701", "wastesurv"},
			{"A801", "swampsurv"},
			{"7900", "researchbonus"},
			{"6F00", "giftofwater"},
			{"9A00", "corpselord"},
			{"6600", "lictorlord"},
			{"8B00", "summon1"},
			{"D800", "adeptsacr"},
			{"6B01", "mastersmith"},
			{"8400", "alchemy"},
			{"7E00", "eyeloss"},
			{"A301", "falsearmy"},
			{"8900", "defender"},
			{"7700", "forbidden light"},
			{"C701", "taxcollector"},
			{"C801", "cannotwear"},
			{"7000", "sailingshipsize"},
			{"9A01", "sailingmaxunitsize"},
			{"7100", "flytr"},
			{"7F01", "protf"},
			{"B800", "heretic"},
			{"6301", "autodishealer"},
			{"AA00", "patrolbonus"},
			{"B500", "prec"},
			{"5801", "tmpfiregems"},
			{"5901", "tmpairgems"},
			{"5A01", "tmpwatergems"},
			{"5B01", "tmpearthgems"},
			{"5C01", "tmpastralgems"},
			{"5D01", "tmpdeathgems"},
			{"5E01", "tmpnaturegems"},
			{"5F01", "tmpglamourgems"},
			{"6201", "autohealer"},
			{"7A00", "supplybonus"},
			{"8100", "airbr"},
			{"1E00", "gf"},
			{"1F00", "ga"},
			{"2000", "gw"},
			{"2100", "ge"},
			{"2200", "gs"},
			{"2300", "gd"},
			{"2400", "gn"},
			{"2500", "gg"},
			{"2600", "gb"},
			{"6C01", "reanimH"},
			{"6D01", "reanimD"},
			{"0E01", "dragonlord"},
			{"AF01", "crossbreeder"},
			{"CD01", "patience"},
			{"B401", "batstartsum1"},
			
			{"7A05", "noforgebonus"},
			{"8F05", "crown"},
			{"3101", "hp"},
			{"5D04", "twistfate"},
			{"3E02", "nationrebate#"},
			{"5202", "mason"},
			{"6402", "blesssacredonly"},
			{"8901", "returning"},
			{"AA01", "mapspeed"},
			{"DF01", "noaging"},
			
			{"0101", "transformwearer"},
			{"0701", "feeblemindprovince"},
			{"0902", "supayasummonbonus"},
			{"0F01", "curseattacker"},
			{"2A01", "seduce"},
			{"3501", "bearergainsinsanity"},
			{"3801", "bearergainsinsanitypermonth"},
			{"3901", "infernoret"},
			{"3A01", "kokytosret"},
			{"3C01", "heat"},
			//{"3F02", "costdiscountamount"},
			{"4002", "wintermove"},
			{"4102", "unhindered"},
			{"5E02", "floating"},
			{"5F02", "spiritsight"},
			{"6002", "invisible"},
			{"6401", "autodisgrinder"},
			{"6501", "noagingland"},
			{"6502", "fastcast"},
			{"6800", "petrification"},
			{"7200", "xpgainpermonth"},
			{"7300", "extralife"},
			{"7400", "douse"},
			{"8602", "animalawe"},
			{"AE00", "stormpower"},
			{"B501", "batstartsum2"},
			{"B601", "batstartsum3"},
			{"BD01", "batstartsum5d6"},
			{"BF00", "iceprot"},
			{"C401", "gold"},
			{"C601", "inspiringres"},
			{"CA00", "acidres"},
			{"CB01", "autocompete"},
			{"D300", "inquisitor"},
			{"D500", "assassin"},
			{"D801", "incscale"},
			{"DC00", "cold"},
			{"E500", "flyingmaxtotalsize"},
			{"E600", "flyingmapmove"},
			{"EF00", "maxdeadhp"},

			{"5302", "swift"},
			{"7B01", "taskmaster"},
			{"7C00", "leper"},
			{"7D00", "siegebonus"},
			{"7E01", "invulnerable"},
			{"7F00", "horrormarkattacker"},
			{"8000", "entangle"},
			{"8405", "minsize"},
			{"8505", "maxsize"},
			{"8201", "minstrtoequip"},
			{"8301", "minhandstoequip"},
			{"8600", "deathgemonkill"},
			{"8700", "deathexplosion"},
			{"8800", "chanceofattackbyknights"},
			{"9B00", "singleuse"},
			{"9C00", "spreaddom"},
			{"A401", "foolscouts"},
			{"B101", "monstermustbepresent"},
			{"B201", "deathbanish"},
			{"C901", "onlyuseablebyfliersormounted"},
			{"CF01", "masterrit"},
			{"DE01", "overcharged"},
			{"3702", "startitem"},
			{"3B02", "swimming"},
			{"B300", "countsasfemale"},
			{"9502", "neverblind"},
			{"CA02", "itemspellreqpath"},
			{"3504", "attackbymonster"},
			{"9605", "jinnlamp"},
			{"9705", "stackduplicates"},
			{"9F05", "eatforyouth"},
			
			{"AD02", "localsun"},
			{"BC00", "poisonarmor"},
			{"E100", "curserandomunits"},
			{"3701", "voidbanishchance"},
			{"4D01", "voidret"},
			{"7B00", "falsesupply"},
			{"AF00", "stormimmune"},
			{"8902", "farsail"},
			{"7800", "lesserhorrorattackchance"},
			{"6004", "falseregen"},
			{"F303", "truesight"},
			{"7805", "itemcost1"},
			{"7905", "itemcost2"},
			{"3804", "fireelementals"},
			{"3904", "airelementals"},
			{"3A04", "waterelementals"},
			{"3B04", "earthelementals"},
			{"9B05", "heavyitem"},
			{"8704", "dreamenhancer"},
			{"9000", "summoner1d6"},
			{"9100", "summoner2d6"},
			{"B002", "unseen"},
			
	};
	

//	6901	Extra arm slot? Copper arm only [likely extra arm]
//	6A01	Extra arm slot? Copper arm only
//	7201	? Magic eyes only [prevents healing eye loss]
//	DA00	?Seduction gender modifier? [code suggests this goes one way only, I am not certain which]
//	E300	Picus' or Procas' axe [+2 mr, +5 strength, +10 fear if two or more of these items used]
//	E701	?Only usable by Shas? [seems unused]
//	EE01	?Only usable by Shas? [seems unused]
	
//			CA02	? Black Mirror Only [seems unused]

// 3f02 [unknown effect]
// 9502 [something to do with eyes and losing them]
// 9d02 [#islance]



	
	private static String values[][] = {{"bless", "luck", "", "airshield", "barkskin", "", "", "", "bers", "", "", "", "", "coldaura", "", "" },
										{"stoneskin", "fly", "quickness", "", "", "", "", "", "", "", "antimagic", "ethereal", "ironskin", "proudsteed", "comslave", "enlargement" },
										{"", "", "", "", "slashres", "bluntres", "pierceres", "", "limitedenlargement", "", "", "", "", "", "", "" },
										{"", "", "", "", "float", "", "", "", "", "", "", "", "", "", "", "" },
										{"", "invulnerable", "run", "", "", "", "trample", "", "", "nofind", "", "soulvortex", "", "", "", "fireshield" },
										{"", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "" },
										{"foolsluck", "", "", "", "", "", "", "", "", "", "blur", "", "", "", "", "" },
										{"", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "" },
										{"disease", "curse", "", "", "", "", "", "", "", "", "", "", "", "", "", "cursed" },
										{"", "", "", "", "", "", "mute", "chestwound", "crippled", "feeblemind", "nhwound", "", "", "", "", "" },
										{"", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "" },
										{"", "", "", "", "", "", "", "", "", "", "", "", "", "", "", "" }};

	public static void main(String[] args) {
		run();
	}
	
	public static void run() {
		FileInputStream stream = null;
        List<Item> itemList = new ArrayList<Item>();

		try {
			BufferedWriter writer = new BufferedWriter(new FileWriter("items.txt"));
			BufferedWriter writerUnknown = new BufferedWriter(new FileWriter("itemsUnknown.txt"));
	        long startIndex = Starts.ITEM;
	        int ch;
			stream = new FileInputStream(EXE_NAME);			
			stream.skip(startIndex);
			List<String> unknownAttributes = new ArrayList<String>();
			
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
				
				Item item = new Item();
				item.parameters = new TreeMap<String, Object>();
				item.parameters.put("id", rowNumber);
				item.parameters.put("name", name.toString());
				short constlevel = getBytes1(startIndex + 36);
				item.parameters.put("constlevel", constlevel == -1 ? "" : constlevel*2 + 1);
				short mainpath = getBytes1(startIndex + 37);
				String[] paths = {"F", "A", "W", "E", "S", "D", "N", "G", "B"};
				item.parameters.put("mainpath", mainpath == -1 ? "" : paths[mainpath]);
				item.parameters.put("mainlevel", getBytes1(startIndex + 39));
				short secondarypath = getBytes1(startIndex + 38);
				item.parameters.put("secondarypath", secondarypath == -1 ? "" : paths[secondarypath]);
				short secondarylevel = getBytes1(startIndex + 40);
				item.parameters.put("secondarylevel", secondarylevel == 0 ? "" : secondarylevel);
				short type = getBytes1(startIndex + 41);
				String[] types = {"1-h wpn", "2-h wpn", "missile", "shield", "armor", "helm", "boots", "misc", "barding"};
				item.parameters.put("type", type < 1 ? "" : types[type-1]);
				int weapon = getBytes2(startIndex + 44);
				item.parameters.put("weapon", weapon == 0 ? "" : weapon);
				int armor = getBytes2(startIndex + 46);
				item.parameters.put("armor", armor == 0 ? "" : armor);
				item.parameters.put("spell", getString(startIndex + 48));
				
				List<AttributeValue> attributes = getAttributes(startIndex + Starts.ITEM_ATTRIBUTE_OFFSET);
				
				for (AttributeValue attr : attributes) {
					boolean found = false;
					for (int x = 0; x < KNOWN_ITEM_ATTRS.length; x++) {
						if (KNOWN_ITEM_ATTRS[x][0].equals(attr.attribute)) {
							found = true;
							if (KNOWN_ITEM_ATTRS[x][1].endsWith("#")) {
								int i = 1;
								for (String value : attr.values) {
									item.parameters.put(KNOWN_ITEM_ATTRS[x][1].replace("#", i+""), Integer.parseInt(value));
									i++;
								}
							} else {
								switch (KNOWN_ITEM_ATTRS[x][1]) {
								case ("elemental"):
									item.parameters.put("F", attr.values.get(0));
									item.parameters.put("A", attr.values.get(0));
									item.parameters.put("W", attr.values.get(0));
									item.parameters.put("E", attr.values.get(0));
									break;
								case ("sorcery"):
									item.parameters.put("S", attr.values.get(0));
									item.parameters.put("D", attr.values.get(0));
									item.parameters.put("N", attr.values.get(0));
									item.parameters.put("G", attr.values.get(0));
									break;
								case ("all"):
									item.parameters.put("F", attr.values.get(0));
									item.parameters.put("A", attr.values.get(0));
									item.parameters.put("W", attr.values.get(0));
									item.parameters.put("E", attr.values.get(0));
									item.parameters.put("S", attr.values.get(0));
									item.parameters.put("D", attr.values.get(0));
									item.parameters.put("N", attr.values.get(0));
									item.parameters.put("G", attr.values.get(0));
									item.parameters.put("B", attr.values.get(0));
									break;
								case ("elementrange"):
									item.parameters.put("firerange", attr.values.get(0));
									item.parameters.put("airrange", attr.values.get(0));
									item.parameters.put("waterrange", attr.values.get(0));
									item.parameters.put("earthrange", attr.values.get(0));
									break;
								case ("sorceryrange"):
									item.parameters.put("astralrange", attr.values.get(0));
									item.parameters.put("deathrange", attr.values.get(0));
									item.parameters.put("naturerange", attr.values.get(0));
									item.parameters.put("glamourrange", attr.values.get(0));
									break;
								case ("allrange"):
									item.parameters.put("firerange", attr.values.get(0));
									item.parameters.put("airrange", attr.values.get(0));
									item.parameters.put("waterrange", attr.values.get(0));
									item.parameters.put("earthrange", attr.values.get(0));
									item.parameters.put("astralrange", attr.values.get(0));
									item.parameters.put("deathrange", attr.values.get(0));
									item.parameters.put("naturerange", attr.values.get(0));
									item.parameters.put("glamourrange", attr.values.get(0));
									item.parameters.put("bloodrange", attr.values.get(0));
									break;
								case ("forbidden light"): //HACK
//									item.parameters.put("F", 2);
//									item.parameters.put("S", 2);
									break;
								case("crown"): //HACK
									item.parameters.put("type", "crown");
									item.parameters.put(KNOWN_ITEM_ATTRS[x][1], attr.values.get(0));
									break;
								case("typeres"):
									long restricted = Long.parseLong(attr.values.get(0));
									item.parameters.put("cannotwear", Long.toUnsignedString(restricted));
									if ((restricted & 2L) != 0) {
										item.parameters.put("nomounted", "1");
									}
									if ((restricted & 1073741824L) != 0) {
										item.parameters.put("noinanim", "1");
									}
									break;
								case("typereq"):
									long required = Long.parseLong(attr.values.get(0));
									for (String[] requiredType : REQUIRED_TYPES) {
										if ((required & Long.parseLong(requiredType[0])) != 0) {
											item.parameters.put(requiredType[1], "1");
										}
									}
									break;
								default:
									item.parameters.put(KNOWN_ITEM_ATTRS[x][1], attr.values.get(0));
								}
							}
						}
					}
					if (!found) {
						item.parameters.put("\tUnknown Attribute<" + attr.attribute + ">", attr.values.get(0));							
						unknownAttributes.add(attr.attribute);
					}
				}
				
				if (attributes.contains(new AttributeValue("8500"))) {
					item.parameters.put("startbattlespell", "");
					item.parameters.put("autocombatspell", getString(startIndex + 84));
				} else {
					item.parameters.put("startbattlespell", getString(startIndex + 84));
					item.parameters.put("autocombatspell", "");
				}
				
				List<String> largeBitmap = largeBitmap(startIndex + Starts.ITEM_BITMAP_START, values);
				for (String bit : largeBitmap) {
					if (bit.equals("airshield")) {
						item.parameters.put(bit, 80);
					}
					else if (bit.equals("invulnerable")) {
						item.parameters.put(bit, 25);
					} else {
						if (bit.startsWith("Unknown")) {
							System.out.println("Unknown bit for item " + item.parameters.get("name") + ": " + bit); 
						}
						item.parameters.put(bit, 1);
					}
				}
				
				itemList.add(item);

				stream = new FileInputStream(EXE_NAME);		
				startIndex = startIndex + Starts.ITEM_SIZE;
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
			FileOutputStream fos = CSVWriter.getFOS("BaseI", SSType.XLSX);
			BufferedWriter   csv = CSVWriter.getBFW("BaseI", SSType.CSV);
			XSSFSheet sheet = wb.createSheet();

			int rowNum = 0;
			for (Item item : itemList) {
				if (rowNum == 0) {
					XSSFRow row = sheet.createRow(rowNum);
					for (int i = 0; i < items_columns.length; i++) {
						row.getCell(i, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK).setCellValue(items_columns[i]);
					}
					rowNum++;
				}
				XSSFRow row = sheet.createRow(rowNum);
				for (int i = 0; i < items_columns.length; i++) {
					Object object = item.parameters.get(items_columns[i]);
					if (object != null) {
						row.getCell(i, Row.MissingCellPolicy.CREATE_NULL_AS_BLANK).setCellValue(object.toString());
					}
				}
				dumpTextFile(item, writer);
				rowNum++;
			}

			dumpUnknown(unknownAttributes, writerUnknown);
			
			writerUnknown.close();
			writer.close();
			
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
	
	private static void dumpTextFile(Item item, BufferedWriter writer) throws IOException {
		Object name = item.parameters.get("name");
		Object id = item.parameters.get("id");
		writer.write(name.toString() + "(" + id + ")");
		writer.newLine();
		for (Map.Entry<String, Object> entry : item.parameters.entrySet()) {
			if (!entry.getKey().equals("name") && !entry.getKey().equals("id") && entry.getValue() != null && !entry.getValue().equals("")) {
				writer.write("\t" + entry.getKey() + ": " + entry.getValue());
				writer.newLine();
			}
		}
		writer.newLine();
	}

	private static class Item {
		Map<String, Object> parameters;
	}

}
