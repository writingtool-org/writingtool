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
package org.writingtool.dialogs;

import java.awt.Container;
import java.awt.Dimension;
import java.awt.Font;
import java.awt.Frame;
import java.awt.GridBagConstraints;
import java.awt.GridBagLayout;
import java.awt.Image;
import java.awt.Insets;
import java.awt.Toolkit;
import java.awt.event.ActionEvent;
import java.awt.event.ActionListener;
import java.awt.event.ItemEvent;
import java.awt.event.WindowEvent;
import java.awt.event.WindowListener;
import java.util.ResourceBundle;

import javax.swing.JButton;
import javax.swing.JComboBox;
import javax.swing.JDialog;
import javax.swing.JLabel;
import javax.swing.JPanel;
import javax.swing.JProgressBar;
import javax.swing.ToolTipManager;

import org.writingtool.WtDocumentCache;
import org.writingtool.WtDocumentsHandler;
import org.writingtool.WtLanguageTool;
import org.writingtool.WtLinguisticServices;
import org.writingtool.WtQuotesDetection;
import org.writingtool.WtSingleDocument;
import org.writingtool.WtDocumentCache.TextParagraph;
import org.writingtool.config.WtConfiguration;
import org.writingtool.tools.WtDocumentCursorTools;
import org.writingtool.tools.WtMessageHandler;
import org.writingtool.tools.WtOfficeTools;
import org.writingtool.tools.WtOfficeTools.DocumentType;

import com.sun.star.beans.XPropertySet;
import com.sun.star.lang.Locale;
import com.sun.star.text.XParagraphCursor;
import com.sun.star.uno.UnoRuntime;

import org.writingtool.tools.WtVersionInfo;

/**
 * Dialog to change paragraphs by AI
 * @since 1.1
 * @author Fred Kruse
 */
public class WtQuotesChangeDialog extends Thread implements ActionListener {
  
//  private final static int dialogWidth = 700;
//  private final static int dialogHeight = 150;

  private boolean debugMode = false;
  private boolean debugModeTm = false;
  
  private final ResourceBundle messages;
  private final JDialog dialog;
  private final Container contentPane;
  private final JButton close;
  private final JProgressBar checkProgress;
  private final Image ltImage;
  
  private final JLabel changeQuotesToLabel;
  private final JLabel numChangesLabel;
  private final JLabel numWrongQuotesLabel;
  private final JComboBox<String> quotes;
  private final JButton changeQuotes;
  
  private final JLabel changeSingleQuotesToLabel;
  private final JLabel numSingleChangesLabel;
  private final JLabel numWrongSingleQuotesLabel;
  private final JComboBox<String> singleQuotes;
  private final JButton changeSingleQuotes;
  
  private final JPanel mainPanel;

  private WtSingleDocument currentDocument;
  private DocumentType documentType;
  private WtQuotesDetection quotesDetection;
  
  private int numWrongQuotes = 0;
  private int numChanges = 0;
  private int quoteIndex = 0;
  
  private int numWrongSingleQuotes = 0;
  private int numSingleChanges = 0;
  private int singleQuoteIndex = 0;

  private int dialogX = -1;
  private int dialogY = -1;
  private boolean atWork = false;

  /**
   * the constructor of the class creates all elements of the dialog
   */
  public WtQuotesChangeDialog(WtSingleDocument document, ResourceBundle messages) {
    long startTime = 0;
    if (debugModeTm) {
      startTime = System.currentTimeMillis();
    }
    ltImage = WtOfficeTools.getWtImage();
    this.messages = messages;
    
    dialog = new JDialog();
    contentPane = dialog.getContentPane();

    quotesDetection = new WtQuotesDetection(document.getMultiDocumentsHandler().getContext());

    changeQuotesToLabel = new JLabel(messages.getString("quotesDialogChangeToLabel") + ":");
    quotes = new JComboBox<String>(getPossibleQuotes());
    numChangesLabel = new JLabel("(" + numChanges + " " + messages.getString("quotesDialogNumberChangesLabel") + ")");
    numWrongQuotesLabel = new JLabel(numWrongQuotes + " " + messages.getString("quotesDialogNumberWrongLabel"));
    changeQuotes = new JButton (messages.getString("quotesDialogChangeButton"));

    changeSingleQuotesToLabel = new JLabel(messages.getString("quotesDialogChangeSingleToLabel") + ":");
    singleQuotes = new JComboBox<String>(getPossibleSingleQuotes());
    numSingleChangesLabel = new JLabel("(" + numSingleChanges + " " + messages.getString("quotesDialogNumberChangesLabel") + ")");
    numWrongSingleQuotesLabel = new JLabel(numWrongSingleQuotes + " " + messages.getString("quotesDialogNumberWrongLabel"));
    changeSingleQuotes = new JButton (messages.getString("quotesDialogChangeButton"));

    close = new JButton (messages.getString("allDialogButtonClose"));
    mainPanel = new JPanel();
    
    checkProgress = new JProgressBar();
    checkProgress.setStringPainted(true);
    checkProgress.setIndeterminate(false);
    try {
      Locale locale = WtLinguisticServices.getLocale(document.getLanguage());
      if (!WtDocumentsHandler.isJavaLookAndFeelSet()) {
        WtDocumentsHandler.setJavaLookAndFeel();
      }
      currentDocument = document;
      documentType = document.getDocumentType();
      String txt = document.getDocumentCache().getDocAsString();
      numWrongQuotes = quotesDetection.numNotCorrectQuotes(txt, 0);
      numWrongQuotesLabel.setText(numWrongQuotes + " " + messages.getString("quotesDialogNumberWrongLabel"));
      numWrongSingleQuotes = quotesDetection.numNotCorrectSingleQuotes(txt, 0, locale);
      numWrongSingleQuotesLabel.setText(numWrongSingleQuotes + " " + messages.getString("quotesDialogNumberWrongLabel"));
      if (debugMode) {
        WtMessageHandler.printToLogFile("CheckDialog: LtCheckDialog: LtCheckDialog called");
      }

      if (dialog == null) {
        WtMessageHandler.printToLogFile("CheckDialog: LtCheckDialog: LtCheckDialog == null");
      }
      String dialogName = messages.getString("quotesDialogTitle");
      dialog.setName(dialogName);
      dialog.setTitle(dialogName + " (" + WtVersionInfo.getWtNameWithInformation() + ")");
      dialog.setDefaultCloseOperation(JDialog.DISPOSE_ON_CLOSE);
      ((Frame) dialog.getOwner()).setIconImage(ltImage);

      Font dialogFont = changeQuotesToLabel.getFont();
      if (debugModeTm) {
        long runTime = System.currentTimeMillis() - startTime;
          WtMessageHandler.printToLogFile("CheckDialog: Time to initialise Languages: " + runTime);
          startTime = System.currentTimeMillis();
      }

      if (debugModeTm) {
        long runTime = System.currentTimeMillis() - startTime;
          WtMessageHandler.printToLogFile("CheckDialog: Time to initialise suggestions, etc.: " + runTime);
          startTime = System.currentTimeMillis();
      }
      
      changeQuotes.setFont(dialogFont);
      changeQuotes.addActionListener(this);
      changeQuotes.setActionCommand("changeQuotes");
      changeQuotes.setEnabled(numWrongQuotes > 0);

      changeSingleQuotes.setFont(dialogFont);
      changeSingleQuotes.addActionListener(this);
      changeSingleQuotes.setActionCommand("changeSingleQuotes");
      changeSingleQuotes.setEnabled(numWrongSingleQuotes > 0);

      close.setFont(dialogFont);
      close.addActionListener(this);
      close.setActionCommand("close");

      dialog.addWindowListener(new WindowListener() {
        @Override
        public void windowOpened(WindowEvent e) {
        }
        @Override
        public void windowClosing(WindowEvent e) {
          closeDialog();
        }
        @Override
        public void windowClosed(WindowEvent e) {
        }
        @Override
        public void windowIconified(WindowEvent e) {
          closeDialog();
        }
        @Override
        public void windowDeiconified(WindowEvent e) {
        }
        @Override
        public void windowActivated(WindowEvent e) {
        }
        @Override
        public void windowDeactivated(WindowEvent e) {
        }
      });
      
      quotes.addItemListener(e -> {
        if (e.getStateChange() == ItemEvent.SELECTED) {
          int index = quotes.getSelectedIndex();
          if (index != quoteIndex) {
            try {
              quoteIndex = index;
              numWrongQuotes = quotesDetection.numNotCorrectQuotes(document.getDocumentCache().getDocAsString(), quoteIndex);
              numWrongQuotesLabel.setText(numWrongQuotes + " " + messages.getString("quotesDialogNumberWrongLabel"));
              changeQuotes.setEnabled(numWrongQuotes > 0);
            } catch (Throwable t) {
              WtMessageHandler.showError(t);
            }
          }
        }
      });

      singleQuotes.addItemListener(e -> {
        if (e.getStateChange() == ItemEvent.SELECTED) {
          int index = singleQuotes.getSelectedIndex();
          if (index != singleQuoteIndex) {
            try {
              singleQuoteIndex = index;
              numWrongSingleQuotes = quotesDetection.numNotCorrectSingleQuotes(document.getDocumentCache().getDocAsString(), singleQuoteIndex, locale);
              numWrongSingleQuotesLabel.setText(numWrongSingleQuotes + " " + messages.getString("quotesDialogNumberWrongLabel"));
              changeSingleQuotes.setEnabled(numWrongSingleQuotes > 0);
            } catch (Throwable t) {
              WtMessageHandler.showError(t);
            }
          }
        }
      });

      if (debugModeTm) {
        long runTime = System.currentTimeMillis() - startTime;
          WtMessageHandler.printToLogFile("CheckDialog: Time to initialise Buttons: " + runTime);
          startTime = System.currentTimeMillis();
      }
      
      //  Define Text panels

      //  Define first left panel
      JPanel leftPanel1 = new JPanel();
      leftPanel1.setLayout(new GridBagLayout());
      GridBagConstraints cons = new GridBagConstraints();
      cons.insets = new Insets(0, 0, 0, 0);
      cons.gridx = 0;
      cons.gridy = 0;
      cons.anchor = GridBagConstraints.NORTHWEST;
      cons.fill = GridBagConstraints.BOTH;
      cons.weightx = 0.0f;
      cons.weighty = 0.0f;
      leftPanel1.add(changeQuotesToLabel, cons);
      cons.weightx = 10.0f;
      cons.weighty = 10.0f;
      cons.gridy++;
      leftPanel1.add(quotes, cons);
      cons.gridy++;
      leftPanel1.add(numChangesLabel, cons);
      cons.gridy++;
      leftPanel1.add(numWrongQuotesLabel, cons);
      
      //  Define double quotes panel
      JPanel doubleQuotesPanel = new JPanel();
      doubleQuotesPanel.setLayout(new GridBagLayout());
      cons = new GridBagConstraints();
      cons.insets = new Insets(0, 4, 0, 4);
      cons.gridx = 0;
      cons.gridy = 0;
      cons.anchor = GridBagConstraints.NORTHWEST;
      cons.fill = GridBagConstraints.BOTH;
      cons.weightx = 10.0f;
      cons.weighty = 10.0f;
      doubleQuotesPanel.add(leftPanel1, cons);
      cons.gridx++;
      cons.insets = new Insets(16, 4, 0, 4);
      cons.anchor = GridBagConstraints.NORTHEAST;
      cons.fill = GridBagConstraints.NONE;
      cons.weightx = 1.0f;
      cons.weighty = 1.0f;
      doubleQuotesPanel.add(changeQuotes, cons);

      //  Define second left panel
      JPanel leftPanel2 = new JPanel();
      leftPanel2.setLayout(new GridBagLayout());
      cons = new GridBagConstraints();
      cons.insets = new Insets(0, 0, 0, 0);
      cons.gridx = 0;
      cons.gridy = 0;
      cons.anchor = GridBagConstraints.NORTHWEST;
      cons.fill = GridBagConstraints.BOTH;
      cons.weightx = 0.0f;
      cons.weighty = 0.0f;
      leftPanel2.add(changeSingleQuotesToLabel, cons);
      cons.weightx = 10.0f;
      cons.weighty = 10.0f;
      cons.gridy++;
      leftPanel2.add(singleQuotes, cons);
      cons.gridy++;
      leftPanel2.add(numSingleChangesLabel, cons);
      cons.gridy++;
      leftPanel2.add(numWrongSingleQuotesLabel, cons);
      
      //  Define single quotes panel
      JPanel singleQuotesPanel = new JPanel();
      singleQuotesPanel.setLayout(new GridBagLayout());
      cons = new GridBagConstraints();
      cons.insets = new Insets(0, 4, 0, 4);
      cons.gridx = 0;
      cons.gridy = 0;
      cons.anchor = GridBagConstraints.NORTHWEST;
      cons.fill = GridBagConstraints.BOTH;
      cons.weightx = 10.0f;
      cons.weighty = 10.0f;
      singleQuotesPanel.add(leftPanel2, cons);
      cons.gridx++;
      cons.insets = new Insets(16, 4, 0, 4);
      cons.anchor = GridBagConstraints.NORTHEAST;
      cons.fill = GridBagConstraints.NONE;
      cons.weightx = 1.0f;
      cons.weighty = 1.0f;
      singleQuotesPanel.add(changeSingleQuotes, cons);

      //  Define main panel
      mainPanel.setLayout(new GridBagLayout());
      GridBagConstraints cons1 = new GridBagConstraints();
      cons1.insets = new Insets(8, 4, 8, 4);
      cons1.gridx = 0;
      cons1.gridy = 0;
      cons1.anchor = GridBagConstraints.NORTHWEST;
      cons1.fill = GridBagConstraints.BOTH;
      cons1.weightx = 10.0f;
      cons1.weighty = 10.0f;
      mainPanel.add(doubleQuotesPanel, cons1);
      cons1.gridy++;
      mainPanel.add(singleQuotesPanel, cons1);
      cons1.gridy++;
      cons1.weightx = 0.0f;
      cons1.weighty = 0.0f;
      cons1.fill = GridBagConstraints.NONE;
      cons1.anchor = GridBagConstraints.SOUTHEAST;
      mainPanel.add(close, cons1);

      //  Define check progress panel
      JPanel checkProgressPanel = new JPanel();
      checkProgressPanel.setLayout(new GridBagLayout());
      GridBagConstraints cons4 = new GridBagConstraints();
      cons4.insets = new Insets(4, 4, 4, 4);
      cons4.gridx = 0;
      cons4.gridy = 0;
      cons4.anchor = GridBagConstraints.NORTHWEST;
      cons4.fill = GridBagConstraints.HORIZONTAL;
      cons4.weightx = 4.0f;
      cons4.weighty = 0.0f;
      checkProgressPanel.add(checkProgress, cons4);

      contentPane.setLayout(new GridBagLayout());
      cons = new GridBagConstraints();
      cons.insets = new Insets(8, 8, 8, 8);
      cons.gridx = 0;
      cons.gridy = 0;
      cons.anchor = GridBagConstraints.NORTHWEST;
      cons.fill = GridBagConstraints.BOTH;
      cons.weightx = 1.0f;
      cons.weighty = 1.0f;
      contentPane.add(mainPanel, cons);
      cons.gridy++;
      cons.weighty = 0.0f;
      contentPane.add(checkProgressPanel, cons);

      if (debugModeTm) {
        long runTime = System.currentTimeMillis() - startTime;
//        if (runTime > OfficeTools.TIME_TOLERANCE) {
          WtMessageHandler.printToLogFile("CheckDialog: Time to initialise panels: " + runTime);
//        }
          startTime = System.currentTimeMillis();
      }

      dialog.pack();
      // center on screen:
      Dimension screenSize = Toolkit.getDefaultToolkit().getScreenSize();
//      Dimension frameSize = new Dimension(dialogWidth, dialogHeight);
//      dialog.setSize(frameSize);
      Dimension frameSize = dialog.getSize();
      frameSize = new Dimension((int)(frameSize.width * 1.2), (int)(frameSize.height * 1.2));
      dialog.setSize(frameSize);
      dialog.setLocation(screenSize.width / 2 - frameSize.width / 2,
          screenSize.height / 2 - frameSize.height / 2);
      dialog.setLocationByPlatform(true);
      
      ToolTipManager.sharedInstance().setDismissDelay(30000);
      if (debugModeTm) {
        long runTime = System.currentTimeMillis() - startTime;
//        if (runTime > OfficeTools.TIME_TOLERANCE) {
          WtMessageHandler.printToLogFile("CheckDialog: Time to initialise dialog size: " + runTime);
//        }
      }
    } catch (Throwable t) {
      WtMessageHandler.showError(t);
      closeDialog();
    }
  }
  
  @Override
  public void run() {
    try {
      show();
    } catch (Throwable e) {
      WtMessageHandler.showError(e);
    }
  }

  /**
   * show the dialog
   * @throws Throwable 
   */
  public void show() throws Throwable {
    if (currentDocument == null || (currentDocument.getDocumentType() != DocumentType.WRITER 
          && currentDocument.getDocumentType() != DocumentType.IMPRESS)) {
      return;
    }
    if (debugMode) {
      WtMessageHandler.printToLogFile("WtQuotesChangeDialog: show: shoe dialog");
    }
    if (dialogX < 0 || dialogY < 0) {
      Dimension screenSize = Toolkit.getDefaultToolkit().getScreenSize();
      Dimension frameSize = dialog.getSize();
      dialogX = screenSize.width / 2 - frameSize.width / 2;
      dialogY = screenSize.height / 2 - frameSize.height / 2;
    }
    dialog.setLocation(dialogX, dialogY);
    dialog.setAutoRequestFocus(true);
    dialog.toFront();
    dialog.setVisible(true);
  }
  
  public void toFront() {
    dialog.setVisible(true);
    dialog.toFront();
  }

  /**
   * Actions of buttons
   */
  @Override
  public void actionPerformed(ActionEvent action) {
    if (!atWork) {
      try {
        if (debugMode) {
          WtMessageHandler.printToLogFile("WtQuotesChangeDialog: actionPerformed: Action: " + action.getActionCommand());
        }
        if (action.getActionCommand().equals("close")) {
          closeDialog();
        } else if (action.getActionCommand().equals("changeQuotes")) {
          changeDoubleQuotes();
        } else if (action.getActionCommand().equals("changeSingleQuotes")) {
          changeSingleQuotes();
        }
      } catch (Throwable e) {
        WtMessageHandler.showError(e);
        closeDialog();
      }
    }
  }
  
  private void replaceParagraph(TextParagraph textPara, String str, Locale locale, WtDocumentCursorTools docCursor) 
      throws Throwable {
    XParagraphCursor pCursor = docCursor.getParagraphCursor(textPara);
    if (pCursor == null) {
      return;
    }
    pCursor.gotoStartOfParagraph(false);
    pCursor.gotoEndOfParagraph(true);
    pCursor.setString(str);
    XPropertySet xCursorProps = UnoRuntime.queryInterface(
        XPropertySet.class, pCursor );
    xCursorProps.setPropertyValue ( "CharLocale", locale);
  }
 
  private void changeDoubleQuotesInText() {
    try {
      changeQuotes.setEnabled(false);
      quotes.setEnabled(false);
      checkProgress.setMinimum(0);
      checkProgress.setMaximum(numWrongQuotes);
      WtDocumentCursorTools docCursor = currentDocument.getDocumentCursorTools();
      WtDocumentCache docCache = currentDocument.getDocumentCache();
      Locale locale = docCache.getDocumentLocale();
      WtConfiguration conf = currentDocument.getMultiDocumentsHandler().getConfiguration();
      WtLanguageTool lt = null;
      boolean useQueue = conf.useTextLevelQueue() && !conf.noBackgroundCheck();
      if (useQueue) {
        lt = currentDocument.getMultiDocumentsHandler().getLanguageTool();
      }
      numChanges = 0;
      for(int i = 0; i < docCache.size(); i++) {
        String str = docCache.getFlatParagraph(i);
        String out = quotesDetection.changeToCorrectQuote(str, quoteIndex);
        TextParagraph textPara = docCache.getNumberOfTextParagraph(i);
        int nChanges = quotesDetection.getNumDoubleQuotesChanges();
        if (nChanges > 0) {
          numChanges += nChanges;
          replaceParagraph(textPara, out, locale, docCursor);
          docCache.setFlatParagraph(i, out);
          currentDocument.removeResultCache(i, true);
          currentDocument.removeIgnoredMatch(i, true);
          currentDocument.removePermanentIgnoredMatch(i, true);
          if (useQueue) {
            for (int j = 1; j < lt.getNumMinToCheckParas().size(); j++) {
              currentDocument.addQueueEntry(i, j, lt.getNumMinToCheckParas().get(j), currentDocument.getDocID(), true);
            }
          }
          setProgressValue(numChanges, true);
        }
      }
      numChangesLabel.setText("(" + numChanges + " " + messages.getString("quotesDialogNumberChangesLabel") + ")");
      String txt = currentDocument.getDocumentCache().getDocAsString();
      numWrongQuotes = quotesDetection.numNotCorrectQuotes(txt, quoteIndex);
      numWrongQuotesLabel.setText(numWrongQuotes + " " + messages.getString("quotesDialogNumberWrongLabel"));
      changeQuotes.setEnabled(numWrongQuotes > 0);
      quotes.setEnabled(true);
    } catch (Throwable t) {
      WtMessageHandler.showError(t);
    }
  }

  private void changeSingleQuotesInText() {
    try {
      changeSingleQuotes.setEnabled(false);
      singleQuotes.setEnabled(false);
      checkProgress.setMinimum(0);
      checkProgress.setMaximum(numWrongSingleQuotes);
      WtDocumentCursorTools docCursor = currentDocument.getDocumentCursorTools();
      WtDocumentCache docCache = currentDocument.getDocumentCache();
      Locale locale = docCache.getDocumentLocale();
      WtConfiguration conf = currentDocument.getMultiDocumentsHandler().getConfiguration();
      WtLanguageTool lt = null;
      boolean useQueue = conf.useTextLevelQueue() && !conf.noBackgroundCheck();
      if (useQueue) {
        lt = currentDocument.getMultiDocumentsHandler().getLanguageTool();
      }
      numSingleChanges = 0;
      for(int i = 0; i < docCache.size(); i++) {
        String str = docCache.getFlatParagraph(i);
        String out = quotesDetection.changeToCorrectSingleQuote(str, singleQuoteIndex, locale);
        TextParagraph textPara = docCache.getNumberOfTextParagraph(i);
        int nChanges = quotesDetection.getNumSingleQuotesChanges();
        if (nChanges > 0) {
          numSingleChanges += nChanges;
          replaceParagraph(textPara, out, locale, docCursor);
          docCache.setFlatParagraph(i, out);
          currentDocument.removeResultCache(i, true);
          currentDocument.removeIgnoredMatch(i, true);
          currentDocument.removePermanentIgnoredMatch(i, true);
          if (useQueue) {
            for (int j = 1; j < lt.getNumMinToCheckParas().size(); j++) {
              currentDocument.addQueueEntry(i, j, lt.getNumMinToCheckParas().get(j), currentDocument.getDocID(), true);
            }
          }
          setProgressValue(numSingleChanges, true);
        }
      }
      numSingleChangesLabel.setText("(" + numSingleChanges + " " + messages.getString("quotesDialogNumberChangesLabel") + ")");
      String txt = currentDocument.getDocumentCache().getDocAsString();
      numWrongSingleQuotes = quotesDetection.numNotCorrectSingleQuotes(txt, quoteIndex, locale);
      numWrongSingleQuotesLabel.setText(numWrongSingleQuotes + " " + messages.getString("quotesDialogNumberWrongLabel"));
      changeSingleQuotes.setEnabled(numWrongSingleQuotes > 0);
      singleQuotes.setEnabled(true);
    } catch (Throwable t) {
      WtMessageHandler.showError(t);
    }
  }

  private void changeDoubleQuotes() throws Throwable {
    if (documentType == DocumentType.WRITER) {
      Thread t = new Thread(new Runnable() {
        public void run() {
          try {
            changeDoubleQuotesInText();
          } catch (Throwable e) {
            WtMessageHandler.showError(e);
            closeDialog();
          }
        }
      });
      t.start();
    }
  }

  private void changeSingleQuotes() throws Throwable {
    if (documentType == DocumentType.WRITER) {
      Thread t = new Thread(new Runnable() {
        public void run() {
          try {
            changeSingleQuotesInText();
          } catch (Throwable e) {
            WtMessageHandler.showError(e);
            closeDialog();
          }
        }
      });
      t.start();
    }
  }

  void setProgressValue(int value, boolean setText) throws Throwable {
    int max = checkProgress.getMaximum();
    int val = value < 0 ? 1 : value + 1;
    if (val > max) {
      val = max;
    }
    checkProgress.setValue(val);
    if (setText) {
      int p = (int) (((val * 100) / max) + 0.5);
      checkProgress.setString(p + " %  ( " + val + " / " + max + " )");
      checkProgress.setStringPainted(true);
    }
  }

  /**
   * returns an array of all possible double quote pairs supported by WT
   */
  private String[] getPossibleQuotes() {
    try {
      int nQuotes = WtQuotesDetection.startSymbols.size();
      String quotes[] = new String[nQuotes];
      for (int i = 0; i < nQuotes; i++) {
        quotes[i] = WtQuotesDetection.startSymbols.get(i) + " " + WtQuotesDetection.endSymbols.get(i);
      }
      return quotes;
    } catch (Throwable t) {
      WtMessageHandler.showError(t);
      return new String[0];
    }
  }

  /**
   * returns an array of all possible single quote pairs supported by WT
   */
  private String[] getPossibleSingleQuotes() {
    try {
      int nQuotes = WtQuotesDetection.singleStartSymbols.size();
      String quotes[] = new String[nQuotes];
      for (int i = 0; i < nQuotes; i++) {
        quotes[i] = WtQuotesDetection.singleStartSymbols.get(i) + " " + WtQuotesDetection.singleEndSymbols.get(i);
      }
      return quotes;
    } catch (Throwable t) {
      WtMessageHandler.showError(t);
      return new String[0];
    }
  }

  /**
   * closes the dialog
   */
  public void closeDialog() {
    dialog.setVisible(false);
//    if (debugMode) {
      WtMessageHandler.printToLogFile("WtQuotesChangeDialog: closeDialog: Close change quotes dialog");
//    }
    atWork = false;
    WtDocumentsHandler.closeChangeQuotesDialog();
  }
  

}
