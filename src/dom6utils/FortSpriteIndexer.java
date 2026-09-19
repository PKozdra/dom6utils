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
import java.awt.image.BufferedImage;
import java.io.BufferedReader;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.util.Arrays;
import java.util.List;

import javax.imageio.ImageIO;

public class FortSpriteIndexer {
	private static final int SCANLINE = 800;

	private static byte[] data;
	private static int version;

	public static void main(String[] args) {
		run();
	}

	public static void run() {
		try {
			data = Files.readAllBytes(Paths.get("misc.trs"));
			if (data[0] != 'T' || data[1] != 'C' || data[2] != 'S' || data[3] != 'F') {
				System.err.println("misc.trs is not a TCSF file");
				return;
			}
			version = u16(6);
			Path fortsPath = Files.createDirectories(Paths.get("forts"));
			Files.walkFileTree(fortsPath, new DirCleaner());
			try (BufferedReader reader = Files.newBufferedReader(Paths.get("csv_output", "forts.csv"), StandardCharsets.UTF_8)) {
				List<String> header = Arrays.asList(reader.readLine().split("\t"));
				int idCol = header.indexOf("id");
				int spriteCol = header.indexOf("sprite");
				int mapspriteCol = header.indexOf("mapsprite");
				String line;
				while ((line = reader.readLine()) != null) {
					String[] cells = line.split("\t");
					int id = Integer.parseInt(cells[idCol]);
					write(Integer.parseInt(cells[spriteCol]), fortsPath.resolve("fort_" + String.format("%04d", id) + ".png"));
					write(Integer.parseInt(cells[mapspriteCol]), fortsPath.resolve("fortmap_" + String.format("%04d", id) + ".png"));
				}
			}
		} catch (IOException e) {
			e.printStackTrace();
		}
	}

	private static void write(int frame, Path path) throws IOException {
		BufferedImage image = decode(frame);
		if (image == null) {
			System.err.println("No frame " + frame + " for " + path);
			return;
		}
		ImageIO.write(image, "png", path.toFile());
	}

	private static BufferedImage decode(int frame) {
		int count = u16(4);
		if (frame < 0 || frame >= count) {
			return null;
		}
		int entry = 12 + frame * 12;
		int w = data[entry] & 0xff;
		int h = data[entry + 1] & 0xff;
		if (w == 0) {
			w = 256;
		}
		if (h == 0) {
			h = 256;
		}
		long unpacked = u32(entry + 4);
		long packed = u32(entry + 8);
		BufferedImage image = new BufferedImage(w, h, BufferedImage.TYPE_INT_ARGB);
		if (unpacked != 0) {
			for (int i = 0; i < w * h; i++) {
				image.setRGB(i % w, i / w, argb(u16((int) unpacked + i * 2), -1));
			}
		} else if (packed != 0 && version < 4) {
			int off = (int) packed;
			int[] raster = new int[SCANLINE * h];
			int chunks = u16(off);
			off += 2;
			int dst = 0;
			for (int c = 0; c <= chunks; c++) {
				int blank = u16(off);
				int colorField = u16(off + 2);
				off += 4;
				dst += blank / 2;
				int n = colorField == 0xffff ? 0 : colorField + 1;
				for (int k = 0; k < n; k++) {
					raster[dst] = u16(off);
					off += 2;
					dst++;
				}
			}
			for (int y = 0; y < h; y++) {
				for (int x = 0; x < w; x++) {
					image.setRGB(x, y, argb(raster[y * SCANLINE + x], -1));
				}
			}
		} else if (packed != 0) {
			int off = (int) packed;
			int explicitAlpha = u16(off);
			int chunks = u16(off + 2);
			off += 4;
			int cursor = 0;
			for (int c = 0; c < chunks; c++) {
				int[] blank = run(off);
				off = blank[1];
				int[] color = run(off);
				off = color[1];
				cursor += blank[0];
				for (int k = 0; k < color[0]; k++) {
					int pixel = u16(off);
					off += 2;
					int alpha = -1;
					if (explicitAlpha == 1) {
						alpha = data[off] & 0xff;
						off++;
					}
					if (cursor < w * h) {
						image.setRGB(cursor % w, cursor / w, argb(pixel, alpha));
						cursor++;
					}
				}
			}
		}
		return image;
	}

	private static int[] run(int off) {
		int marker = data[off] & 0xff;
		if (marker == 0xff) {
			int value = ((data[off + 1] & 0xff) << 16) | ((data[off + 2] & 0xff) << 8) | (data[off + 3] & 0xff);
			return new int[] {value, off + 4};
		}
		return new int[] {marker, off + 1};
	}

	private static int argb(int pixel, int alpha) {
		int r = (pixel >> 8) & 0xf8;
		int g = (pixel >> 3) & 0xfc;
		int b = (pixel & 0x1f) << 3;
		if (alpha < 0) {
			if (r == 0 && g == 0 && b == 0) {
				alpha = 0;
			} else if (r > 0xf5 && g == 0 && b > 0xf5) {
				r = 0;
				b = 0;
				alpha = 0x80;
			} else {
				alpha = 0xff;
			}
		}
		return (alpha << 24) | (r << 16) | (g << 8) | b;
	}

	private static int u16(int off) {
		return ((data[off] & 0xff) << 8) | (data[off + 1] & 0xff);
	}

	private static long u32(int off) {
		return ((long) (data[off] & 0xff) << 24) | ((data[off + 1] & 0xff) << 16) | ((data[off + 2] & 0xff) << 8) | (data[off + 3] & 0xff);
	}
}
