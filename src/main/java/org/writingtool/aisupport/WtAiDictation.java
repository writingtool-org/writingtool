/* WritingTool, a LibreOffice Extension based on LanguageTool 
 * Copyright (C) 2024 Fred Kruse (https://writingtool.org)
 * 
 * This library is free software; you can redistribute it and/or
 * modify it under the terms of the GNU Lesser General Public
 * License as published by the Free Software Foundation; either
 * version 2.1 of the License, or (at your option) any later version.
 *
 * This library is distributed in the hope that it will be useful,
 * but WITHOUT ANY WARRANTY; without even the implied warranty of
 * MERCHANTABILITY or FITNESS FOR A PARTICULAR PURPOSE.  See the GNU
 * Lesser General Public License for more details.
 *
 * You should have received a copy of the GNU Lesser General Public
 * License along with this library; if not, write to the Free Software
 * Foundation, Inc., 51 Franklin St, Fifth Floor, Boston, MA  02110-1301
 * USA
 */
package org.writingtool.aisupport;

import java.io.ByteArrayInputStream;
import java.io.ByteArrayOutputStream;
import java.io.IOException;
import java.net.URI;
import java.net.http.HttpClient;
import java.net.http.HttpRequest;
import java.net.http.HttpResponse;
import java.nio.charset.StandardCharsets;
import java.util.UUID;
import java.util.concurrent.ExecutorService;
import java.util.concurrent.Executors;

import javax.sound.sampled.AudioFileFormat;
import javax.sound.sampled.AudioFormat;
import javax.sound.sampled.AudioInputStream;
import javax.sound.sampled.AudioSystem;
import javax.sound.sampled.DataLine;
import javax.sound.sampled.LineUnavailableException;
import javax.sound.sampled.TargetDataLine;

import org.json.JSONObject;
import org.writingtool.WritingTool;
import org.writingtool.WtDocumentsHandler;
import org.writingtool.WtProtocolHandler;
import org.writingtool.WtSingleDocument;
import org.writingtool.config.WtConfiguration;
import org.writingtool.tools.WtMessageHandler;
import org.writingtool.tools.WtOfficeGraphicTools;
import org.writingtool.tools.WtOfficeTools.DocumentType;

import com.sun.star.beans.PropertyState;
import com.sun.star.beans.PropertyValue;
import com.sun.star.container.XIndexContainer;
import com.sun.star.ui.ItemStyle;
import com.sun.star.ui.XModuleUIConfigurationManagerSupplier;
import com.sun.star.ui.XUIConfigurationManager;
import com.sun.star.uno.UnoRuntime;
import com.sun.star.uno.XComponentContext;

/**
 * Records speech from the microphone (until stop is called), sends it to
 * LocalAI (/v1/audio/transcriptions), and outputs the recognized text.
 * 
 * @since 27.1
 * @author Fred Kruse
 */
public class WtAiDictation {

  private String endpoint;
  private String model;
  private String language;
  private boolean usePrompt;

  private int silenceLevel;
  private int pauseMs;
  private int minVoicedMs;
  private int maxChunkSec;
  private WtSingleDocument currentDocument;


  // 16 kHz, 16 Bit, mono, signed, little endian
  private static final AudioFormat FORMAT = new AudioFormat(16000f, 16, 1, true, false);
  private static final int BYTES_PER_SEC = 32000;
  private static final int BLOCK_BYTES = 4096;               // = 128 ms
  private static final int BLOCK_MS = BLOCK_BYTES * 1000 / BYTES_PER_SEC;
  private static final int N_STATUSBAR_ITEM = 5;

  private final HttpClient http = HttpClient.newHttpClient();

  private volatile boolean running;
  private volatile String lastText = "";
  
  public WtAiDictation() {
    try {
      WtDocumentsHandler documents = WritingTool.getDocumentsHandler();
      currentDocument = WritingTool.getDocumentsHandler().getCurrentDocument();
      language = currentDocument.getLanguage().getShortCode();
      WtConfiguration config = documents.getConfiguration();
      endpoint = config.aiDictationUrl();
      model = config.aiDictationModel();
      usePrompt = config.getAiDictationUsePrompt();
      silenceLevel = config.getAiDictationSilenceLevel();
      pauseMs = config.getAiDictationPauseMs();
      minVoicedMs = config.getAiDictationMinVoicedMs();
      maxChunkSec = config.getAiDictationMaxChunkSec();
    } catch (Throwable e) {
      WtMessageHandler.showError(e);
      usePrompt = false;
    }
  }

  public boolean isRunning() {
      return running;
  }

  /**
   * Starts the record
   */
  public synchronized void start() throws LineUnavailableException {
    if (running) {
        return;
    }
    try {
      setRecordItem();
//      WtMessageHandler.printToLogFile("WtAiDictation: start: " + endpoint + ", model: " + model + ", language: " + language +
//              ", usePrompt: " + usePrompt + ", silenceLevel: " + silenceLevel + ", pauseMs: " + pauseMs +
//              ", minVoicedMs: " + minVoicedMs + ", maxChunkSec: " + maxChunkSec);
      DataLine.Info info = new DataLine.Info(TargetDataLine.class, FORMAT);
      if (!AudioSystem.isLineSupported(info)) {
          throw new LineUnavailableException("Kein Mikrofon mit 16 kHz / 16 Bit / mono verfügbar");
      }
      TargetDataLine line = (TargetDataLine) AudioSystem.getLine(info);
      line.open(FORMAT);
      line.start();
  
      lastText = "";
      ExecutorService worker = Executors.newSingleThreadExecutor();   // hält die Reihenfolge
      running = true;
      new Thread(() -> recordLoop(line, worker), "dictation-recorder").start();
    } catch (Throwable e) {
      WtMessageHandler.showError(e);
      stop();
    }
  }


  /** Stops the record and writes the recognized text to the document
   * 
   */
  public synchronized void stop() {
    try {
      running = false;
      removeRecordItem();
    } catch (Throwable e) {
      WtMessageHandler.showError(e);
    }
  }
  
  public String test() throws Throwable {
    byte[] pcm = new byte[0];
    return upload(toWav(pcm), "");
  }

  /**
   * do the record
   */
  private void recordLoop(TargetDataLine line, ExecutorService worker) {
    ByteArrayOutputStream chunk = new ByteArrayOutputStream();
    byte[] buf = new byte[BLOCK_BYTES];
    int silentMs = 0;
    int voicedMs = 0;

    try {
      while (running) {
        int n = line.read(buf, 0, buf.length);
        if (n <= 0) {
          continue;
        }
        chunk.write(buf, 0, n);

        if (rms(buf, n) >= silenceLevel) {
          voicedMs += BLOCK_MS;
          silentMs = 0;
        } else {
          silentMs += BLOCK_MS;
        }

        // Only silence -> reset the chunk
        if (voicedMs == 0 && silentMs >= pauseMs) {
          chunk.reset();
          silentMs = 0;
          continue;
        }

        boolean pause = voicedMs >= minVoicedMs && silentMs >= pauseMs;
        boolean tooLong = chunk.size() > maxChunkSec * BYTES_PER_SEC;
        if (pause || tooLong) {
          if (voicedMs >= minVoicedMs) {
            submit(worker, chunk.toByteArray());
          }
          chunk.reset();
          silentMs = 0;
          voicedMs = 0;
        }
      }
      // don't forget the last chunk
      if (voicedMs >= minVoicedMs) {
        submit(worker, chunk.toByteArray());
      }
    } finally {
      line.stop();
      line.close();
      worker.shutdown();   // write the last chunks after stop() is called
    }
  }

  private void submit(ExecutorService worker, byte[] pcm) {
    worker.submit(() -> {
      try {
        String json = upload(toWav(pcm), usePrompt ? lastText : "");
        String text = parseJasonOutput(json);
        if (!text.isEmpty()) {
          lastText = tail(lastText + " " + text, 200);
          text += "\r";
          writeToDocument(text);
        }
      } catch (Throwable e) {
        WtMessageHandler.showError(e);
      }
    });
  }

  /**
   * test the bytes for silence
   */
  private static double rms(byte[] b, int len) {
    long sum = 0;
    for (int i = 0; i + 1 < len; i += 2) {
      short s = (short) ((b[i + 1] << 8) | (b[i] & 0xFF));
      sum += (long) s * s;
    }
    return Math.sqrt(sum / (len / 2.0));
  }

  /**
   * Converts PCM to WAV
   */
  private static byte[] toWav(byte[] pcm) throws IOException {
    AudioInputStream ais = new AudioInputStream(
            new ByteArrayInputStream(pcm), FORMAT, pcm.length / FORMAT.getFrameSize());
    ByteArrayOutputStream wav = new ByteArrayOutputStream();
    AudioSystem.write(ais, AudioFileFormat.Type.WAVE, wav);
    return wav.toByteArray();
  }

  /**
   * Uploads the WAV to LocalAI and returns the JSON response
   */
  private String upload(byte[] wav, String prompt) throws Exception {
    String boundary = "----Dictation" + UUID.randomUUID();
    ByteArrayOutputStream body = new ByteArrayOutputStream();
    writeField(body, boundary, "model", model);
    writeField(body, boundary, "language", language);

    if (!prompt.isBlank()) {
      writeField(body, boundary, "prompt", prompt.trim());
    }
    body.write(("--" + boundary + "\r\n"
        + "Content-Disposition: form-data; name=\"file\"; filename=\"chunk.wav\"\r\n"
        + "Content-Type: audio/wav\r\n\r\n").getBytes(StandardCharsets.UTF_8));
    body.write(wav);
    body.write(("\r\n--" + boundary + "--\r\n").getBytes(StandardCharsets.UTF_8));

    HttpRequest request = HttpRequest.newBuilder(URI.create(endpoint))
        .header("Content-Type", "multipart/form-data; boundary=" + boundary)
        .POST(HttpRequest.BodyPublishers.ofByteArray(body.toByteArray()))
        .build();

    HttpResponse<String> response = http.send(request, HttpResponse.BodyHandlers.ofString(StandardCharsets.UTF_8));
    if (response.statusCode() != 200) {
      throw new IOException("HTTP " + response.statusCode() + ": " + response.body());
    }
    return response.body();
  }

  private static void writeField(ByteArrayOutputStream out, String boundary,
                                  String name, String value) throws IOException {
      out.write(("--" + boundary + "\r\n"
              + "Content-Disposition: form-data; name=\"" + name + "\"\r\n\r\n"
              + value + "\r\n").getBytes(StandardCharsets.UTF_8));
  }

  /**
   * Parse the Jason output
   */
  private String parseJasonOutput(String text) throws Throwable {
    try {
      JSONObject jsonObject = new JSONObject(text);
      return jsonObject.getString("text");
    } catch (Throwable e) {
      WtMessageHandler.showError(e);
      return "";
    }
  }
    
  /**
   * tail of string, max length
   */
  private static String tail(String s, int max) {
    s = s.trim();
    return s.length() <= max ? s : s.substring(s.length() - max);
  }

  /**
   * Write the text to the document
   * @throws Throwable 
   */
  private void writeToDocument(String text) throws Throwable {
//    WtMessageHandler.showMessage("Recognized text: \n" + text);
    WtSingleDocument currentDocument = WritingTool.getDocumentsHandler().getCurrentDocument();
    DocumentType documentType = currentDocument.getDocumentType();
    if (documentType == DocumentType.WRITER) {
      WtAiParagraphChanging.insertText(text, currentDocument.getXComponent(), false);
    } else {
      WtOfficeGraphicTools.insertDrawText(text, 256, 128, currentDocument.getXComponent());
    }
  }
  
  private void setRecordItem() throws Throwable {
    XComponentContext xContext = WritingTool.getDocumentsHandler().getContext();
    XModuleUIConfigurationManagerSupplier supplier = UnoRuntime.queryInterface(XModuleUIConfigurationManagerSupplier.class, 
        xContext.getServiceManager().createInstanceWithContext("com.sun.star.ui.ModuleUIConfigurationManagerSupplier", xContext));
    XUIConfigurationManager cfg = supplier.getUIConfigurationManager("com.sun.star.text.TextDocument");

    XIndexContainer items = UnoRuntime.queryInterface(XIndexContainer.class, cfg.getSettings("private:resource/statusbar/statusbar", true));
    
    short style = ItemStyle.OWNER_DRAW | ItemStyle.ALIGN_CENTER;

    PropertyValue[] item = new PropertyValue[] {
        new PropertyValue("CommandURL", 0, WtProtocolHandler.WT_AI_RECORD_COMMAND, PropertyState.DIRECT_VALUE),
        new PropertyValue("Style", 0, 0, PropertyState.DIRECT_VALUE),
        new PropertyValue("Width", 0, (short) 150, PropertyState.DIRECT_VALUE),
//        new PropertyValue("Width", 0, ItemStyle.AUTO_SIZE, PropertyState.DIRECT_VALUE),
        new PropertyValue("Visible", 0, true, PropertyState.DIRECT_VALUE),
        new PropertyValue("Style", 0, style, PropertyState.DIRECT_VALUE)
    };
    items.insertByIndex(N_STATUSBAR_ITEM, item);
    cfg.replaceSettings("private:resource/statusbar/statusbar", items);
  }
  
  private void removeRecordItem() throws Throwable {
    XComponentContext xContext = WritingTool.getDocumentsHandler().getContext();
    XModuleUIConfigurationManagerSupplier supplier = UnoRuntime.queryInterface(XModuleUIConfigurationManagerSupplier.class, 
        xContext.getServiceManager().createInstanceWithContext("com.sun.star.ui.ModuleUIConfigurationManagerSupplier", xContext));
    XUIConfigurationManager cfg = supplier.getUIConfigurationManager("com.sun.star.text.TextDocument");

    XIndexContainer items = UnoRuntime.queryInterface(XIndexContainer.class, cfg.getSettings("private:resource/statusbar/statusbar", true));
    items.removeByIndex(N_STATUSBAR_ITEM);
    cfg.replaceSettings("private:resource/statusbar/statusbar", items);
  }

}
