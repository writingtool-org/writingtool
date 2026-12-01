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

import java.awt.Color;
import java.awt.Container;
import java.awt.Dimension;
import java.awt.FlowLayout;
import java.awt.Font;
import java.awt.Frame;
import java.awt.GridBagConstraints;
import java.awt.GridBagLayout;
import java.awt.Image;
import java.awt.Insets;
import java.awt.Point;
import java.awt.Toolkit;
import java.awt.datatransfer.Clipboard;
import java.awt.datatransfer.DataFlavor;
import java.awt.event.ActionEvent;
import java.awt.event.ActionListener;
import java.awt.event.ComponentEvent;
import java.awt.event.ComponentListener;
import java.awt.event.ItemEvent;
import java.awt.event.ItemListener;
import java.awt.event.KeyEvent;
import java.awt.event.KeyListener;
import java.awt.event.MouseAdapter;
import java.awt.event.MouseEvent;
import java.awt.event.WindowEvent;
import java.awt.event.WindowFocusListener;
import java.awt.event.WindowListener;
import java.awt.image.BufferedImage;
import java.io.BufferedReader;
import java.io.File;
import java.io.FileInputStream;
import java.io.FileOutputStream;
import java.io.FileReader;
import java.io.FileWriter;
import java.io.IOException;
import java.io.InputStream;
import java.io.PrintWriter;
import java.net.URL;
import java.util.ArrayList;
import java.util.List;
import java.util.Properties;
import java.util.ResourceBundle;

import javax.imageio.ImageIO;
import javax.swing.BorderFactory;
import javax.swing.ImageIcon;
import javax.swing.JButton;
import javax.swing.JCheckBox;
import javax.swing.JComboBox;
import javax.swing.JDialog;
import javax.swing.JFileChooser;
import javax.swing.JLabel;
import javax.swing.JMenuItem;
import javax.swing.JPanel;
import javax.swing.JPopupMenu;
import javax.swing.JProgressBar;
import javax.swing.JScrollPane;
import javax.swing.JSlider;
import javax.swing.JTabbedPane;
import javax.swing.JTextField;
import javax.swing.JTextPane;
import javax.swing.SwingUtilities;
import javax.swing.ToolTipManager;
import javax.swing.UIManager;
import javax.swing.event.ChangeEvent;
import javax.swing.event.ChangeListener;
import javax.swing.event.DocumentEvent;
import javax.swing.event.DocumentListener;

import org.languagetool.Language;
import org.languagetool.Languages;
import org.writingtool.WtDocumentCache;
import org.writingtool.WtDocumentsHandler;
import org.writingtool.WtSingleDocument;
import org.writingtool.WtDocumentCache.TextParagraph;
import org.writingtool.WtDocumentsHandler.WaitDialogThread;
import org.writingtool.aisupport.WtAiParagraphChanging;
import org.writingtool.aisupport.WtAiRemote;
import org.writingtool.aisupport.WtAiTranslateDocument;
import org.writingtool.config.WtConfiguration;
import org.writingtool.menus.WtTextContextMenu;
import org.writingtool.tools.WtGeneralTools;
import org.writingtool.tools.WtMessageHandler;
import org.writingtool.tools.WtOfficeDrawTools;
import org.writingtool.tools.WtOfficeGraphicTools;
import org.writingtool.tools.WtOfficeTools;
import org.writingtool.tools.WtViewCursorTools;
import org.writingtool.tools.WtOfficeTools.DocumentType;
import org.writingtool.tools.WtVersionInfo;

import com.sun.star.lang.Locale;
import com.sun.star.lang.XComponent;

/**
 * Dialog to change paragraphs by AI
 * @since 1.0
 * @author Fred Kruse
 */
public class WtAiDialog extends Thread implements ActionListener {
  
  private final static String AI_DIALOG_FILE_NAME = "WT_AI_Dialog.dat";
  private final static String TRANSLATE_INSTRUCTION = "Print the translation of the following text in English (no comments)";
  
  private final static float DEFAULT_TEMPERATURE = 0.7f;
  private final static int DEFAULT_STEP = 30;
  private final static int TMP_IMG_MAX = 10;
  private final static String TEMP_IMAGE_FILE_NAME = "tmpImage_";
  private final static String TEMP_IMAGE_FILE_EXT = ".png";
  private final static String AI_TEMP_INSTRUCTION_FILE_NAME = "WT_AI_Instructions.dat";
  private final static String AI_SYSTEM_INSTRUCTION_FILE_NAME = "WT_AI_System_Instructions.dat";
  private final static int MAX_INSTRUCTIONS = 30;
  private final static int SHIFT1 = 14;
  private final static int DEFAULT_DIALOG_WIDTH = 700;
  private final static int DEFAULT_DIALOG_HEIGHT = 750;

  private static JTabbedPane imageTabs = null;
  private static List<WtAiImage> images = null;
  private static File fileToSave = null;
  private static File fileToLoad = null;
  
  private int imageWidth = 512;
  private int imageHeight = 512;
  private int imageNumber = 1;

  private boolean debugMode = WtOfficeTools.DEBUG_MODE_AI > 0;
  private boolean debugModeTm = false;
  
  private final ResourceBundle messages;
  private final JDialog dialog;
  private final Container contentPane;
  private JProgressBar checkProgress;
  private final Image ltImage;
  private final WtAiTextContextMenu textContextMenuInstance;
  
  private final JTabbedPane instructionPanel;
  private final JLabel instructionLabel;
  private final JLabel translationLabel;
  private final JLabel directInstructionLabel;
  private final JLabel imgInstructionLabel;
  private final JComboBox<String> instruction;
  private final JLabel languageLabel;
  private final JComboBox<String> language;
  private final JLabel paragraphLabel;
  private final JTextPane paragraph;
  private final JTextPane translationText;
  private final JTextPane directInstruction;
  private final JLabel resultLabel;
  private final JTextPane result;
  private final JLabel temperatureLabel;
  private final JSlider temperatureSlider;
  private final JButton execute; 
  private final JButton translate; 
  private final JButton copyResult; 
  private final JButton reset; 
  private final JButton loadChapter; 
  private final JButton clear; 
  private final JButton undo;
  private final JButton createImage;
  private final JButton overrideParagraph; 
  private final JButton addToParagraph;
  private final JButton help; 
  private final JButton close;
  private final JButton helpImg; 
  private final JButton closeImg;
  
  private final JTextField imgInstruction;
  private final JLabel excludeLabel;
  private final JTextField exclude;
  private final JLabel imageLabel;
  private final JLabel imageWidthLabel;
  private final JTextField imageWidthValueField;
  private final JLabel imageHeightLabel;
  private final JTextField imageHeightValueField;
  private final JLabel imageNumberLabel;
  private final JTextField imageNumberValueField;
  private final JLabel stepLabel;
  private final JSlider stepSlider;
  
  private final JButton changeImage;
  private final JButton newImage;
  private final JButton loadImage;
  private final JButton clipboardImage;
  private final JButton translateFirst;
  private final JButton removeImage;
  private final JButton removeAllImages;
  private final JButton saveImage;
  private final JButton insertImage;

  private final JCheckBox referenceImage;
  
  private final JTabbedPane mainPanel;
  private final JPanel mainImagePanel;
  private final JPanel mainTextPanel;

  private WtSingleDocument currentDocument;
  private WtDocumentsHandler documents;
  private WtConfiguration config;
  private DocumentType documentType;
  
  private int dialogX = -1;
  private int dialogY = -1;
  private int dialogWidth = DEFAULT_DIALOG_WIDTH;
  private int dialogHeight = DEFAULT_DIALOG_HEIGHT;
  
  private List<String> instructionList = new ArrayList<>();
  private List<String> systemInstructionList = new ArrayList<>();
  private String saveText;
  private String saveResult;
  private String paraText;
  private String resultText;
  private String imgInstText;
  private String instText;
  private String dInstText;
  private String translText = null;
  private String startLang;
  private String selectedLang;
  private Locale locale;
  private Locale translLocale = null;
  private static final int IMAGE_CONNECT_TIMEOUT = 10000;
  private static final int IMAGE_READ_TIMEOUT = 120000;
  private boolean atWork = false;
  private volatile WtAiRemote activeRemote = null;   // running AI request (can be cancelled when the dialog is closed)
  private boolean focusLost = false;
  private float temperature = DEFAULT_TEMPERATURE;
  private int seed = randomInteger();
  private int step = DEFAULT_STEP;
  private int instructionIndex = 0;
  private int mainPanelIndex = 0;
  private List<String> urlStrings;

  /**
   * the constructor of the class creates all elements of the dialog
   */
  public WtAiDialog(WtSingleDocument document, WaitDialogThread inf, ResourceBundle messages) {
    long startTime = 0;
    if (debugModeTm) {
      startTime = System.currentTimeMillis();
    }
    this.messages = messages;
    ltImage = WtOfficeTools.getWtImage();
    try {
      documents = document.getMultiDocumentsHandler();
      config = documents.getConfiguration();
      if (!WtDocumentsHandler.isJavaLookAndFeelSet()) {
        WtDocumentsHandler.setJavaLookAndFeel();
      }
      
      currentDocument = document;
      documentType = document.getDocumentType();
    } catch (Throwable t) {
      WtMessageHandler.showError(t);
      closeDialog();
    }
      
    dialog = new JDialog();
    contentPane = dialog.getContentPane();
    instructionPanel = new JTabbedPane();
    instructionLabel = new JLabel(messages.getString("aiDialogInstructionLabel") + ":");
    directInstructionLabel = new JLabel(messages.getString("aiDialogInstructionLabel") + ":");
    instruction = new JComboBox<String>();
    languageLabel = new JLabel(messages.getString("aiDialogLanguageLabel") + ":");
    language = new JComboBox<String>(getPossibleLanguages());
    paragraphLabel = new JLabel(messages.getString("aiDialogParagraphLabel") + ":");
    paragraph = new JTextPane();
    paragraph.setBorder(BorderFactory.createLineBorder(Color.gray));
    translationLabel = new JLabel(messages.getString("aiDialogTranslateLabel") + ":");
    translationText = new JTextPane();
    translationText.setBorder(BorderFactory.createLineBorder(Color.gray));
    directInstruction = new JTextPane();
    directInstruction.setBorder(BorderFactory.createLineBorder(Color.gray));
    resultLabel = new JLabel(messages.getString("aiDialogResultLabel") + ":");
    result = new JTextPane();
    result.setBorder(BorderFactory.createLineBorder(Color.gray));
    execute = new JButton (messages.getString("aiDialogExecuteButton"));
    translate = new JButton (messages.getString("aiDialogTranslateButton")); 
    copyResult = new JButton (messages.getString("aiDialogcopyResultButton")); 
    reset = new JButton (messages.getString("aiDialogResetButton")); 
    loadChapter = new JButton (messages.getString("aiDialogChapterButton")); 
    clear = new JButton (messages.getString("aiDialogClearButton")); 
    undo = new JButton (messages.getString("allDialogButtonUndo")); 
    createImage = new JButton (messages.getString("aiDialogCreateImageButton")); 
    overrideParagraph = new JButton (messages.getString("aiDialogOverrideButton")); 
    addToParagraph = new JButton (messages.getString("aiDialogaddToButton")); 
    help = new JButton (messages.getString("allDialogButtonHelp")); 
    close = new JButton (messages.getString("allDialogButtonClose")); 
    helpImg = new JButton (messages.getString("allDialogButtonHelp")); 
    closeImg = new JButton (messages.getString("allDialogButtonClose"));
    
    imgInstructionLabel = new JLabel(messages.getString("aiDialogInstructionLabel") + ":");
    imgInstruction = new JTextField();
    excludeLabel = new JLabel(messages.getString("aiDialogImgExcludeLabel") + ":");
    exclude = new JTextField();
    imageLabel = new JLabel(messages.getString("aiDialogImgImageLabel") + ":");
    if (imageTabs == null) {
      imageTabs = new JTabbedPane();
      imageTabs.addMouseListener(new MouseAdapter() {
        @Override
        public void mousePressed(MouseEvent e) { maybeShowPopup(e); }

        @Override
        public void mouseReleased(MouseEvent e) { maybeShowPopup(e); }

        private void maybeShowPopup(MouseEvent e) {
            if (!e.isPopupTrigger()) return;

            int index = imageTabs.indexAtLocation(e.getX(), e.getY());
            if (index < 0) return; // no click on a tab

            imageTabs.setSelectedIndex(index);
            if (e.getButton() == MouseEvent.BUTTON3) {
              JPopupMenu popup = new WtAiImageTabPopupMenu();
              popup.show(imageTabs, e.getX(), e.getY());
            }
        }
      });
    }

    loadPropertiesFromFile();
    
    imageTabs.setSize(imageWidth, imageWidth);
    imageTabs.setBackground(Color.LIGHT_GRAY);
    imageTabs.setOpaque(true);
    imageTabs.removeAll();
    if (images == null) {
      images = new ArrayList<>();
    }
    for (int i = 0; i < images.size(); i++) {
      imageTabs.addTab(images.get(i).title, images.get(i).frame);
      imageTabs.setTabComponentAt(imageTabs.getTabCount() - 1, new ClosableTabComponent(imageTabs));
      imageTabs.setBackground(null);
      imageTabs.setSelectedIndex(i);
      imageTabs.revalidate();
      setImagesSize();
      imageHeight = images.get(i).height;
      imageWidth = images.get(i).width;
    }

    imageWidthLabel = new JLabel(messages.getString("aiDialogImgWidthLabel") + ":");
    imageWidthValueField = new JTextField("   ", 3);
    imageWidthValueField.setMinimumSize(new Dimension(50, 28));  // without this the box is just a few pixels small, but why?
    imageWidthValueField.setText("" + imageWidth);
    imageHeightLabel = new JLabel(messages.getString("aiDialogImgHeightLabel") + ":");
    imageHeightValueField = new JTextField("   ", 3);
    imageHeightValueField.setMinimumSize(new Dimension(50, 28));  // without this the box is just a few pixels small, but why?
    imageHeightValueField.setText("" + imageHeight);
    imageNumberLabel = new JLabel(messages.getString("aiDialogImgNumberLabel") + ":");
    imageNumberValueField = new JTextField("   ", 3);
    imageNumberValueField.setMinimumSize(new Dimension(50, 28));  // without this the box is just a few pixels small, but why?
    imageNumberValueField.setText("" + imageNumber);
    
    changeImage = new JButton (messages.getString("aiDialogImgChangeImageButton"));
    newImage = new JButton (messages.getString("aiDialogImgNewImageButton"));
    translateFirst = new JButton (messages.getString("aiDialogImgTranslateFirstButton"));
    removeImage = new JButton (messages.getString("aiDialogImgRemoveButton"));
    removeAllImages = new JButton (messages.getString("aiDialogImgRemoveAllButton"));
    loadImage = new JButton (messages.getString("aiDialogImgLoadButton"));
    clipboardImage = new JButton (messages.getString("aiDialogImgClipboardButton"));
    referenceImage = new JCheckBox (messages.getString("aiDialogImgAsReferenceButton"));
    saveImage = new JButton (messages.getString("aiDialogImgSaveButton"));
    insertImage = new JButton (messages.getString("aiDialogImgInsertButton"));
    
    mainPanel = new JTabbedPane();
    mainImagePanel = new JPanel();
    mainTextPanel = new JPanel();
    
    checkProgress = new JProgressBar(0, 100);

    temperatureLabel = new JLabel(messages.getString("aiDialogCreativityLabel") + ":");
    
    temperatureSlider = new JSlider(0, 100, (int)(DEFAULT_TEMPERATURE*100));

    stepLabel = new JLabel(messages.getString("aiDialogImgStepLabel") + ":");
    
    stepSlider = new JSlider(0, 100, step);
    
    checkProgress.setStringPainted(true);
    checkProgress.setIndeterminate(false);
    
    textContextMenuInstance = new WtAiTextContextMenu();

    try {
      if (debugMode) {
        WtMessageHandler.printToLogFile("WtAiDialog: WtAiDialog called");
      }

      
      if (dialog == null) {
        WtMessageHandler.printToLogFile("WtAiDialog: WtAiDialog == null");
      }
      String dialogName = messages.getString("aiDialogTitle");
      dialog.setName(dialogName);
      dialog.setTitle(dialogName + " (" + WtVersionInfo.getWtNameWithInformation() + ")");
      dialog.setDefaultCloseOperation(JDialog.DISPOSE_ON_CLOSE);
      ((Frame) dialog.getOwner()).setIconImage(ltImage);

      Font dialogFont = instructionLabel.getFont();
      instructionLabel.setFont(dialogFont);
      imgInstructionLabel.setFont(dialogFont);
      
      language.setFont(dialogFont);
      language.setSelectedItem(startLang);
      translLocale = WtGeneralTools.getLocalForFullName(startLang);
      selectedLang = startLang;
      language.addItemListener(e -> {
        if (e.getStateChange() == ItemEvent.SELECTED) {
          selectedLang = (String) language.getSelectedItem();
        }
      });
      
      instruction.setFont(dialogFont);
      instruction.setEditable(true);
      instructionList = readInstructions();
      setInstructionItemsFromList();
      if (!instructionList.isEmpty()) {
        instText = instruction.getItemAt(0);
      }
      if (debugModeTm) {
        long runTime = System.currentTimeMillis() - startTime;
          WtMessageHandler.printToLogFile("WtAiDialog: Time to initialise Languages: " + runTime);
          startTime = System.currentTimeMillis();
      }
      if (inf.canceled()) {
        return;
      }
      
      instructionPanel.addChangeListener(new ChangeListener( ) {
        @Override
        public void stateChanged(ChangeEvent e) {
          setButtonState(true);
        }
      });

      paragraphLabel.setFont(dialogFont);
      paragraph.setFont(dialogFont);
      JScrollPane paragraphPane = new JScrollPane(paragraph);
      paragraphPane.setMinimumSize(new Dimension(0, 30));

      translationLabel.setFont(dialogFont);
      translationText.setFont(dialogFont);
      translationText.addKeyListener(new KeyListener() {
        @Override
        public void keyPressed(KeyEvent e) {
          if(e.getKeyCode() == KeyEvent.VK_ENTER && !atWork) {
            Thread t = new Thread(new Runnable() {
              public void run() {
                translate();
              }
            });
            t.start();
          }
        }
        @Override
        public void keyReleased(KeyEvent e) {
        }
        @Override
        public void keyTyped(KeyEvent e) {
          try {
            String txt = translationText.getText();
            if (translText == null && !txt.isEmpty()) {
              translText = txt;
              setButtonState(true);
            } else if (translText != null && txt.isEmpty()) {
              translText = null;
              setButtonState(true);
            }
          } catch (Throwable t) {
            WtMessageHandler.showError(t);
          }
        }
      });
      JScrollPane translationPane = new JScrollPane(translationText);
      translationPane.setMinimumSize(new Dimension(0, 30));

      directInstructionLabel.setFont(dialogFont);
      directInstruction.setFont(dialogFont);
      directInstruction.addKeyListener(new KeyListener() {
        @Override
        public void keyPressed(KeyEvent e) {
          if(e.getKeyCode() == KeyEvent.VK_ENTER && !atWork) {
            Thread t = new Thread(new Runnable() {
              public void run() {
                createText();
              }
            });
            t.start();
          }
        }
        @Override
        public void keyReleased(KeyEvent e) {
        }
        @Override
        public void keyTyped(KeyEvent e) {
          try {
            String txt = directInstruction.getText();
            if (dInstText == null && !txt.isEmpty()) {
              dInstText = txt;
              setButtonState(true);
            } else if (dInstText != null && txt.isEmpty()) {
              dInstText = null;
              setButtonState(true);
            }
          } catch (Throwable t) {
            WtMessageHandler.showError(t);
          }
        }
      });
      JScrollPane directInstructionPane = new JScrollPane(directInstruction);
      directInstructionPane.setMinimumSize(new Dimension(0, 30));
      
      resultLabel.setFont(dialogFont);
      result.setFont(dialogFont);
      
      temperatureLabel.setFont(dialogFont);
      temperatureSlider.setMajorTickSpacing(10);
      temperatureSlider.setMinorTickSpacing(5);
      temperatureSlider.setPaintTicks(true);
      temperatureSlider.setSnapToTicks(true);
      temperatureSlider.addChangeListener(new ChangeListener( ) {
        @Override
        public void stateChanged(ChangeEvent e) {
          int value = temperatureSlider.getValue();
          temperature = (float) (value / 100.);
        }
      });

      stepLabel.setFont(dialogFont);
      stepSlider.setMajorTickSpacing(10);
      stepSlider.setMinorTickSpacing(5);
      stepSlider.setPaintTicks(true);
      stepSlider.addChangeListener(new ChangeListener( ) {
        @Override
        public void stateChanged(ChangeEvent e) {
          step = stepSlider.getValue();
        }
      });
      stepSlider.addKeyListener(new KeyListener() {
        @Override
        public void keyPressed(KeyEvent e) {
          if(e.getKeyCode() == KeyEvent.VK_ENTER && !atWork) {
            Thread t = new Thread(new Runnable() {
              public void run() {
                createImage();
              }
            });
            t.start();
          }
        }
        @Override
        public void keyReleased(KeyEvent e) {
        }
        @Override
        public void keyTyped(KeyEvent e) {
        }
      });
      
      if (WtDocumentsHandler.getJavaLookAndFeelSet() != WtGeneralTools.THEME_SYSTEM) {
        temperatureSlider.setPaintLabels(true);
        stepSlider.setPaintLabels(true);
      }

      JScrollPane resultPane = new JScrollPane(result);
      resultPane.setMinimumSize(new Dimension(0, 30));
      
      if (debugModeTm) {
        long runTime = System.currentTimeMillis() - startTime;
          WtMessageHandler.printToLogFile("WtAiDialog: Time to initialise suggestions, etc.: " + runTime);
          startTime = System.currentTimeMillis();
      }
      if (inf.canceled()) {
        return;
      }
      
      imgInstruction.addKeyListener(new KeyListener() {
        @Override
        public void keyPressed(KeyEvent e) {
          if(e.getKeyCode() == KeyEvent.VK_ENTER && !atWork) {
            Thread t = new Thread(new Runnable() {
              public void run() {
                createImage();
              }
            });
            t.start();
          }
        }
        @Override
        public void keyReleased(KeyEvent e) {
        }
        @Override
        public void keyTyped(KeyEvent e) {
          String txt = imgInstruction.getText();
          if (imgInstText == null && !txt.isEmpty()) {
            imgInstText = txt;
            setButtonState(true);
          } else if (imgInstText != null && txt.isEmpty()) {
            imgInstText = null;
            setButtonState(true);
          }
        }
      });
      
      exclude.addKeyListener(new KeyListener() {
        @Override
        public void keyPressed(KeyEvent e) {
          if(e.getKeyCode() == KeyEvent.VK_ENTER && !atWork) {
            Thread t = new Thread(new Runnable() {
              public void run() {
                createImage();
              }
            });
            t.start();
          }
        }
        @Override
        public void keyReleased(KeyEvent e) {
        }
        @Override
        public void keyTyped(KeyEvent e) {
        }
      });
      
      JTextField iText = (JTextField) instruction.getEditor().getEditorComponent();
      iText.setSelectionColor(imgInstruction.getSelectionColor());
      iText.updateUI();
      
      instruction.getEditor().getEditorComponent().addKeyListener(new KeyListener() {
        @Override
        public void keyPressed(KeyEvent e) {
          if(e.getKeyCode() == KeyEvent.VK_ENTER && !atWork) {
            instText = (String) instruction.getEditor().getItem();
            if (instText != null) {
              Thread t = new Thread(new Runnable() {
                public void run() {
                  createText();
                }
              });
              t.start();
            }
          }
        }
        @Override
        public void keyReleased(KeyEvent e) {
        }
        @Override
        public void keyTyped(KeyEvent e) {
          String txt = (String) instruction.getEditor().getItem();
//          WtMessageHandler.printToLogFile("keyTyped: Instruction: " + txt);
          if (instText == null && !txt.isEmpty()) {
            instText = txt;
            setButtonState(true);
          } else if (instText != null && txt.isEmpty()) {
            instText = null;
            setButtonState(true);
          }
        }
      });

      instruction.addItemListener(new ItemListener() {
        @Override
        public void itemStateChanged(ItemEvent e) {
//          WtMessageHandler.printToLogFile("itemStateChanged: Instruction: " + instruction.getSelectedItem());
          instText = (String) instruction.getSelectedItem();
          setButtonState(true);
        }
      });
      
      imageWidthValueField.getDocument().addDocumentListener(new DocumentListener() {
        @Override
        public void insertUpdate(DocumentEvent e) {
          changedUpdate(e);
        }

        @Override
        public void removeUpdate(DocumentEvent e) {
//          changedUpdate(e);
        }

        @Override
        public void changedUpdate(DocumentEvent e) {
          try {
            int num = Integer.parseInt(imageWidthValueField.getText());
            int diff = num % 8;
            if (diff != 0 || num < 32 || num > 2048) {
              imageWidthValueField.setForeground(Color.RED);
            } else {
              imageWidthValueField.setForeground(null);
              imageWidth = num;
            }
          } catch (Throwable t) {
            WtMessageHandler.showError(t);
            closeDialog();
          }
        }
      });
      
      imageWidthValueField.addKeyListener(new KeyListener() {
        @Override
        public void keyPressed(KeyEvent e) {
          if(e.getKeyCode() == KeyEvent.VK_ENTER && !atWork) {
            Thread t = new Thread(new Runnable() {
              public void run() {
                createImage();
              }
            });
            t.start();
          }
        }
        @Override
        public void keyReleased(KeyEvent e) {
        }
        @Override
        public void keyTyped(KeyEvent e) {
        }
      });
      
      imageHeightValueField.getDocument().addDocumentListener(new DocumentListener() {
        @Override
        public void insertUpdate(DocumentEvent e) {
          changedUpdate(e);
        }

        @Override
        public void removeUpdate(DocumentEvent e) {
//          changedUpdate(e);
        }

        @Override
        public void changedUpdate(DocumentEvent e) {
          try {
            int num = Integer.parseInt(imageHeightValueField.getText());
            int diff = num % 8;
            if (diff != 0 || num < 32 || num > 2048) {
              imageHeightValueField.setForeground(Color.RED);
            } else {
              imageHeightValueField.setForeground(null);
              imageHeight = num;
            }
          } catch (Throwable t) {
            WtMessageHandler.showError(t);
            closeDialog();
          }
        }
      });
      
      imageHeightValueField.addKeyListener(new KeyListener() {
        @Override
        public void keyPressed(KeyEvent e) {
          if(e.getKeyCode() == KeyEvent.VK_ENTER && !atWork) {
            Thread t = new Thread(new Runnable() {
              public void run() {
                createImage();
              }
            });
            t.start();
          }
        }
        @Override
        public void keyReleased(KeyEvent e) {
        }
        @Override
        public void keyTyped(KeyEvent e) {
        }
      });
      
      imageNumberValueField.getDocument().addDocumentListener(new DocumentListener() {
        @Override
        public void insertUpdate(DocumentEvent e) {
          changedUpdate(e);
        }

        @Override
        public void removeUpdate(DocumentEvent e) {
        }

        @Override
        public void changedUpdate(DocumentEvent e) {
          try {
            int num = Integer.parseInt(imageNumberValueField.getText());
            if (num < 1 || num > 9) {
              imageNumberValueField.setForeground(Color.RED);
            } else {
              imageNumberValueField.setForeground(null);
              imageNumber = num;
              changeImage.setEnabled(imageNumber == 1 && !isReferenceImage());
            }
          } catch (Throwable t) {
            WtMessageHandler.showError(t);
            closeDialog();
          }
        }
      });
      
      imageNumberValueField.addKeyListener(new KeyListener() {
        @Override
        public void keyPressed(KeyEvent e) {
          if(e.getKeyCode() == KeyEvent.VK_ENTER && !atWork) {
            Thread t = new Thread(new Runnable() {
              public void run() {
                createImage();
              }
            });
            t.start();
          }
        }
        @Override
        public void keyReleased(KeyEvent e) {
        }
        @Override
        public void keyTyped(KeyEvent e) {
        }
      });
      
      execute.setFont(dialogFont);
      execute.addActionListener(this);
      execute.setActionCommand("execute");
      
      translate.setFont(dialogFont);
      translate.addActionListener(this);
      translate.setActionCommand("translate");
      translate.setVisible(false);
      
      copyResult.setFont(dialogFont);
      copyResult.addActionListener(this);
      copyResult.setActionCommand("copyResult");
      
      reset.setFont(dialogFont);
      reset.addActionListener(this);
      reset.setActionCommand("reset");
      
      loadChapter.setFont(dialogFont);
      loadChapter.addActionListener(this);
      loadChapter.setActionCommand("loadChapter");
      
      clear.setFont(dialogFont);
      clear.addActionListener(this);
      clear.setActionCommand("clear");
      
      undo.setFont(dialogFont);
      undo.addActionListener(this);
      undo.setActionCommand("undo");
      
      createImage.setFont(dialogFont);
      createImage.addActionListener(this);
      createImage.setActionCommand("createImage");
      
      overrideParagraph.setFont(dialogFont);
      overrideParagraph.addActionListener(this);
      overrideParagraph.setActionCommand("overrideParagraph");
      
      addToParagraph.setFont(dialogFont);
      addToParagraph.addActionListener(this);
      addToParagraph.setActionCommand("addToParagraph");
      
      help.setFont(dialogFont);
      help.addActionListener(this);
      help.setActionCommand("help");
      
      close.setFont(dialogFont);
      close.addActionListener(this);
      close.setActionCommand("close");

      helpImg.setFont(dialogFont);
      helpImg.addActionListener(this);
      helpImg.setActionCommand("help");
      
      closeImg.setFont(dialogFont);
      closeImg.addActionListener(this);
      closeImg.setActionCommand("close");

      changeImage.setFont(dialogFont);
      changeImage.addActionListener(this);
      changeImage.setActionCommand("changeImage");
      
      newImage.setFont(dialogFont);
      newImage.addActionListener(this);
      newImage.setActionCommand("newImage");
      
      translateFirst.setFont(dialogFont);
      translateFirst.addActionListener(this);
      translateFirst.setActionCommand("translateFirst");
      
      removeImage.setFont(dialogFont);
      removeImage.addActionListener(this);
      removeImage.setActionCommand("removeImage");
      
      removeAllImages.setFont(dialogFont);
      removeAllImages.addActionListener(this);
      removeAllImages.setActionCommand("removeAllImages");
      
      loadImage.setFont(dialogFont);
      loadImage.addActionListener(this);
      loadImage.setActionCommand("loadImage");
      
      clipboardImage.setFont(dialogFont);
      clipboardImage.addActionListener(this);
      clipboardImage.setActionCommand("clipboardImage");
      
      saveImage.setFont(dialogFont);
      saveImage.addActionListener(this);
      saveImage.setActionCommand("saveImage");
      
      insertImage.setFont(dialogFont);
      insertImage.addActionListener(this);
      insertImage.setActionCommand("insertImage");
      
      referenceImage.setSelected(false);
      referenceImage.addItemListener(e -> {
        if (imageTabs.getSelectedIndex() >= 0) {
          images.get(imageTabs.getSelectedIndex()).isReferenceImage = referenceImage.isSelected();
          imageHeight = images.get(imageTabs.getSelectedIndex()).height;
          imageHeightValueField.setText("" + imageHeight);
          imageWidth = images.get(imageTabs.getSelectedIndex()).width;
          imageWidthValueField.setText("" + imageWidth);
          changeImage.setEnabled(imageNumber == 1 && !isReferenceImage());
        }
      });
      
      imageTabs.addChangeListener(new ChangeListener( ) {
        @Override
        public void stateChanged(ChangeEvent e) {
          int index = imageTabs.getSelectedIndex();
          if (index >= 0 && index < images.size()) {
            referenceImage.setSelected(images.get(index).isReferenceImage);
            imageHeight = images.get(index).height;
            imageHeightValueField.setText("" + imageHeight);
            imageWidth = images.get(index).width;
            imageWidthValueField.setText("" + imageWidth);
          }
        }
      });
      
      dialog.addWindowFocusListener(new WindowFocusListener() {
        @Override
        public void windowGainedFocus(WindowEvent e) {
          if (focusLost) {
            Thread t = new Thread(new Runnable() {
              public void run() {
                try {
                  Point p = dialog.getLocation();
                  dialogX = p.x;
                  dialogY = p.y;
                  if (debugMode) {
                    WtMessageHandler.printToLogFile("WtAiDialog: Window Focus gained: Event = " + e.paramString());
                  }
                  setButtonState(!atWork);
                  currentDocument = getCurrentDocument();
                  if (currentDocument == null) {
                    closeDialog();
                    return;
                  }
                  if (debugMode) {
                    WtMessageHandler.printToLogFile("WtAiDialog: Window Focus gained: new docType = " + currentDocument.getDocumentType());
                  }
                  setText();
                  focusLost = false;
                } catch (Throwable t) {
                  WtMessageHandler.showError(t);
                  closeDialog();
                }
              }
            });
            t.start();
          }
        }
        @Override
        public void windowLostFocus(WindowEvent e) {
          Thread t = new Thread(new Runnable() {
            public void run() {
              try {
                if (debugMode) {
                  WtMessageHandler.printToLogFile("WtAiDialog: Window Focus lost: Event = " + e.paramString());
                }
                setButtonState(false);
                dialog.setEnabled(true);
                focusLost = true;
              } catch (Throwable t) {
                WtMessageHandler.showError(t);
                closeDialog();
              }
            }
          });
          t.start();
        }
      });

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
      
      dialog.addComponentListener(new ComponentListener() {
        @Override
        public void componentResized(ComponentEvent e) {
          setImagesSize();
        }
        @Override
        public void componentMoved(ComponentEvent e) {}
        @Override
        public void componentShown(ComponentEvent e) {}
        @Override
        public void componentHidden(ComponentEvent e) {}
        
      });
      
      if (debugModeTm) {
        long runTime = System.currentTimeMillis() - startTime;
          WtMessageHandler.printToLogFile("WtAiDialog: Time to initialise Buttons: " + runTime);
          startTime = System.currentTimeMillis();
      }
      if (inf.canceled()) {
        return;
      }
      
      //  Define Text panels

      //  Define 1. right panel
      JPanel rightPanel21 = new JPanel();
      rightPanel21.setLayout(new GridBagLayout());
      GridBagConstraints cons21 = new GridBagConstraints();
      cons21.insets = new Insets(2, 0, 2, 0);
      cons21.gridx = 0;
      cons21.gridy = 0;
      cons21.anchor = GridBagConstraints.NORTHWEST;
      cons21.fill = GridBagConstraints.BOTH;
      cons21.weightx = 1.0f;
      cons21.weighty = 0.0f;
      cons21.gridy++;
      rightPanel21.add(execute, cons21);
      rightPanel21.add(translate, cons21);
      cons21.gridy++;
      rightPanel21.add(createImage, cons21);
      cons21.gridy++;
      rightPanel21.add(reset, cons21);
      cons21.gridy++;
      rightPanel21.add(loadChapter, cons21);
      cons21.gridy++;
      rightPanel21.add(clear, cons21);
      cons21.gridy++;
      rightPanel21.add(copyResult, cons21);

      //  Define 2. right panel
      JPanel rightPanel22 = new JPanel();
      rightPanel22.setLayout(new GridBagLayout());
      GridBagConstraints cons22 = new GridBagConstraints();
      cons22.insets = new Insets(2, 0, 2, 0);
      cons22.gridx = 0;
      cons22.gridy = 0;
      cons22.anchor = GridBagConstraints.NORTHWEST;
      cons22.fill = GridBagConstraints.BOTH;
      cons22.weightx = 1.0f;
      cons22.weighty = 0.0f;
      cons22.gridy++;
      cons22.gridy++;
      rightPanel22.add(undo, cons22);
//      cons22.gridy++;
//      rightPanel2.add(createImage, cons22);
      cons22.gridy++;
      rightPanel22.add(addToParagraph, cons22);
      cons22.gridy++;
      rightPanel22.add(overrideParagraph, cons22);

      //  Define 3. right panel
      JPanel rightPanel23 = new JPanel();
      rightPanel23.setLayout(new GridBagLayout());
      GridBagConstraints cons23 = new GridBagConstraints();
      cons23.insets = new Insets(2, 0, 2, 0);
      cons23.gridx = 0;
      cons23.gridy = 0;
      cons23.anchor = GridBagConstraints.NORTHWEST;
      cons23.fill = GridBagConstraints.BOTH;
      cons23.weightx = 1.0f;
      cons23.weighty = 0.0f;
      rightPanel23.add(help, cons23);
      cons23.gridy++;
      rightPanel23.add(close, cons23);
      
      //  Define 1. left panel
      JPanel leftPanel12 = new JPanel();
      leftPanel12.setLayout(new GridBagLayout());
      GridBagConstraints cons12 = new GridBagConstraints();
      cons12.gridx = 0;
      cons12.gridy = 0;
      cons12.anchor = GridBagConstraints.NORTHWEST;
      cons12.fill = GridBagConstraints.BOTH;
      cons12.weightx = 1.0f;
      cons12.weighty = 0.0f;
      cons12.insets = new Insets(SHIFT1, 0, 4, 0);
      cons12.gridy++;
      leftPanel12.add(instructionLabel, cons12);
      cons12.insets = new Insets(4, 0, 4, 0);
      cons12.gridy++;
      leftPanel12.add(instruction, cons12);
      cons12.insets = new Insets(SHIFT1, 0, 4, 0);
      cons12.gridy++;
      leftPanel12.add(paragraphLabel, cons12);
      cons12.insets = new Insets(4, 0, 4, 0);
      cons12.gridy++;
      cons12.weighty = 2.0f;
      leftPanel12.add(paragraphPane, cons12);

      //  Define 2. left panel
      JPanel leftPanel13 = new JPanel();
      leftPanel13.setLayout(new GridBagLayout());
      GridBagConstraints cons13 = new GridBagConstraints();
      cons13.gridx = 0;
      cons13.gridy = 0;
      cons13.anchor = GridBagConstraints.NORTHWEST;
      cons13.fill = GridBagConstraints.BOTH;
      cons13.weightx = 1.0f;
      cons13.weighty = 0.0f;
      cons13.insets = new Insets(SHIFT1, 0, 4, 0);
      cons13.gridy++;
      leftPanel13.add(directInstructionLabel, cons13);
      cons13.insets = new Insets(4, 0, 4, 0);
      cons13.gridy++;
      cons13.weighty = 2.0f;
      leftPanel13.add(directInstruction, cons13);

      //  Define 3. left panel
      JPanel leftPanel15 = new JPanel();
      leftPanel15.setLayout(new GridBagLayout());
      GridBagConstraints cons15 = new GridBagConstraints();
      cons15.gridx = 0;
      cons15.gridy = 0;
      cons15.anchor = GridBagConstraints.NORTHWEST;
      cons15.fill = GridBagConstraints.BOTH;
      cons15.weightx = 1.0f;
      cons15.weighty = 0.0f;
      cons15.insets = new Insets(SHIFT1, 0, 4, 0);
      cons15.gridy++;
      leftPanel15.add(languageLabel, cons15);
      cons15.insets = new Insets(4, 0, 4, 0);
      cons15.gridy++;
      leftPanel15.add(language, cons15);
      cons15.insets = new Insets(SHIFT1, 0, 4, 0);
      cons15.gridy++;
      leftPanel15.add(translationLabel, cons15);
      cons15.insets = new Insets(4, 0, 4, 0);
      cons15.gridy++;
      cons15.weighty = 2.0f;
      leftPanel15.add(translationPane, cons15);

      //  Define 4. left panel
      JPanel leftPanel14 = new JPanel();
      leftPanel14.setLayout(new GridBagLayout());
      GridBagConstraints cons14 = new GridBagConstraints();
      cons14.gridx = 0;
      cons14.gridy = 0;
      cons14.anchor = GridBagConstraints.NORTHWEST;
      cons14.fill = GridBagConstraints.BOTH;
      cons14.weightx = 1.0f;
      cons14.weighty = 0.0f;
      cons14.insets = new Insets(SHIFT1, 0, 4, 0);
      leftPanel14.add(temperatureLabel, cons14);
      cons14.insets = new Insets(0, 0, 0, 0);
      cons14.gridy++;
      leftPanel14.add(temperatureSlider, cons14);

      instructionPanel.add(messages.getString("aiDialogTabParagraph"), leftPanel12);
      instructionPanel.add(messages.getString("aiDialogTabTranslation"), leftPanel15);
      instructionPanel.add(messages.getString("aiDialogTabInstruction"), leftPanel13);
      

      //  Define main text panel
      mainTextPanel.setLayout(new GridBagLayout());
      GridBagConstraints cons1 = new GridBagConstraints();
      cons1.insets = new Insets(SHIFT1, 4, 4, 4);
      cons1.gridx = 0;
      cons1.gridy = 0;
      cons1.anchor = GridBagConstraints.NORTHWEST;
      cons1.fill = GridBagConstraints.BOTH;
      cons1.weightx = 1.0f;
      cons1.weighty = 2.0f;
      mainTextPanel.add(instructionPanel, cons1);
      cons1.gridx++;
      cons1.weightx = 0.0f;
      cons1.weighty = 0.0f;
      mainTextPanel.add(rightPanel21, cons1);
      cons1.insets = new Insets(SHIFT1, 4, 4, 4);
      cons1.gridx = 0;
      cons1.gridy++;
      cons1.weightx = 1.0f;
      mainTextPanel.add(resultLabel, cons1);
      cons1.insets = new Insets(4, 4, 4, 4);
      cons1.gridy++;
      cons1.weighty = 2.0f;
      mainTextPanel.add(resultPane, cons1);
      cons1.gridx++;
      cons1.weightx = 0.0f;
      cons1.weighty = 0.0f;
      mainTextPanel.add(rightPanel22, cons1);
      cons1.insets = new Insets(4, 4, 4, 4);
      cons1.gridx = 0;
      cons1.gridy++;
      cons1.weighty = 2.0f;
      mainTextPanel.add(leftPanel14, cons1);
      cons1.gridx++;
      cons1.weightx = 0.0f;
      cons1.weighty = 0.0f;
      mainTextPanel.add(rightPanel23, cons1);
      
      //  Define Image panels

      //  Define 1. left panel
      JPanel leftPanel1 = new JPanel();
      leftPanel1.setLayout(new GridBagLayout());
      GridBagConstraints cons11 = new GridBagConstraints();
      cons11.gridx = 0;
      cons11.gridy = 0;
      cons11.anchor = GridBagConstraints.NORTHWEST;
      cons11.fill = GridBagConstraints.BOTH;
      cons11.weightx = 1.0f;
      cons11.weighty = 0.0f;
      cons11.insets = new Insets(SHIFT1, 0, 4, 0);
      cons11.gridy++;
      leftPanel1.add(imgInstructionLabel, cons11);
      cons11.insets = new Insets(4, 0, 4, 0);
      cons11.gridy++;
      leftPanel1.add(imgInstruction, cons11);
      cons11.insets = new Insets(SHIFT1, 0, 4, 0);
      cons11.gridy++;
      leftPanel1.add(excludeLabel, cons11);
      cons11.insets = new Insets(4, 0, 4, 0);
      cons11.gridy++;
      leftPanel1.add(exclude, cons11);

      //  Define left panel Image Width and Height 
      JPanel weidthHeightPanel = new JPanel();
      weidthHeightPanel.setLayout(new GridBagLayout());
      cons12 = new GridBagConstraints();
      cons12.gridx = 0;
      cons12.gridy = 0;
      cons12.anchor = GridBagConstraints.NORTHWEST;
      cons12.fill = GridBagConstraints.NONE;
      cons12.weightx = 0.0f;
      cons12.weighty = 0.0f;
      cons12.insets = new Insets(0, 4, 0, 4);
      weidthHeightPanel.add(imageWidthLabel, cons12);
      cons12.gridx++;
      weidthHeightPanel.add(imageWidthValueField, cons12);
      cons12.gridx++;
      weidthHeightPanel.add(imageHeightLabel, cons12);
      cons12.gridx++;
      weidthHeightPanel.add(imageHeightValueField, cons12);
      cons12.gridx++;
      weidthHeightPanel.add(imageNumberLabel, cons12);
      cons12.gridx++;
      weidthHeightPanel.add(imageNumberValueField, cons12);
      cons12.weightx = 1.0f;
      cons12.gridx++;
      weidthHeightPanel.add(referenceImage, cons12);

      //  Define 2. left panel
      JPanel leftPanel2 = new JPanel();
      leftPanel2.setLayout(new GridBagLayout());
      cons12 = new GridBagConstraints();
      cons12.gridx = 0;
      cons12.gridy = 0;
      cons12.anchor = GridBagConstraints.NORTHWEST;
      cons12.fill = GridBagConstraints.BOTH;
      cons12.weightx = 1.0f;
      cons12.weighty = 0.0f;
      cons12.insets = new Insets(SHIFT1, 0, 4, 0);
      cons12.gridy++;
      leftPanel2.add(weidthHeightPanel, cons12);
      cons12.gridy++;
      leftPanel2.add(stepLabel, cons12);
      cons12.insets = new Insets(0, 0, 0, 0);
      cons12.gridy++;
      leftPanel2.add(stepSlider, cons12);

      //  Define 1. right panel
      JPanel rightPanel1 = new JPanel();
      rightPanel1.setLayout(new GridBagLayout());
      cons21 = new GridBagConstraints();
      cons21.insets = new Insets(2, 0, 2, 0);
      cons21.gridx = 0;
      cons21.gridy = 0;
      cons21.anchor = GridBagConstraints.NORTHWEST;
      cons21.fill = GridBagConstraints.BOTH;
      cons21.weightx = 1.0f;
      cons21.weighty = 0.0f;
      cons21.gridy++;
      rightPanel1.add(translateFirst, cons21);
      cons21.gridy++;
      rightPanel1.add(changeImage, cons21);
      cons21.gridy++;
      rightPanel1.add(newImage, cons21);
      cons21.gridy++;
      rightPanel1.add(loadImage, cons21);
      cons21.gridy++;
      rightPanel1.add(clipboardImage, cons21);

      //  Define 2. right panel
      JPanel rightPanel2 = new JPanel();
      rightPanel2.setLayout(new GridBagLayout());
      cons22 = new GridBagConstraints();
      cons22.insets = new Insets(2, 0, 2, 0);
      cons22.gridx = 0;
      cons22.gridy = 0;
      cons22.anchor = GridBagConstraints.NORTHWEST;
      cons22.fill = GridBagConstraints.BOTH;
      cons22.weightx = 1.0f;
      cons22.weighty = 0.0f;
      cons22.gridy++;
      cons22.gridy++;
      rightPanel2.add(removeImage, cons22);
      cons22.gridy++;
      rightPanel2.add(removeAllImages, cons22);
      cons22.gridy++;
      rightPanel2.add(saveImage, cons22);
      cons22.gridy++;
      rightPanel2.add(insertImage, cons22);

      //  Define 3. right panel
      JPanel rightPanel3 = new JPanel();
      rightPanel3.setLayout(new GridBagLayout());
      cons23 = new GridBagConstraints();
      cons23.insets = new Insets(2, 0, 2, 0);
      cons23.gridx = 0;
      cons23.gridy = 0;
      cons23.anchor = GridBagConstraints.NORTHWEST;
      cons23.fill = GridBagConstraints.BOTH;
      cons23.weightx = 1.0f;
      cons23.weighty = 0.0f;
      rightPanel3.add(helpImg, cons23);
      cons23.gridy++;
      rightPanel3.add(closeImg, cons23);

      //  Define main panel
      mainImagePanel.setLayout(new GridBagLayout());
      cons1 = new GridBagConstraints();
      cons1.insets = new Insets(4, 4, 4, 4);
      cons1.gridx = 0;
      cons1.gridy = 0;
      cons1.anchor = GridBagConstraints.NORTHWEST;
      cons1.fill = GridBagConstraints.BOTH;
      cons1.weightx = 1.0f;
      cons1.weighty = 0.0f;
      mainImagePanel.add(leftPanel1, cons1);
      cons1.gridx++;
      cons1.weightx = 0.0f;
      cons1.weighty = 0.0f;
      mainImagePanel.add(rightPanel1, cons1);
      cons1.insets = new Insets(SHIFT1, 4, 4, 4);
      cons1.gridx = 0;
      cons1.gridy++;
      cons1.weightx = 1.0f;
      mainImagePanel.add(imageLabel, cons1);
      cons1.insets = new Insets(4, 4, 4, 4);
      cons1.gridy++;
      cons1.weighty = 2.0f;
      mainImagePanel.add(imageTabs, cons1);
      cons1.gridx++;
      cons1.weightx = 0.0f;
      cons1.weighty = 0.0f;
      mainImagePanel.add(rightPanel2, cons1);
      cons1.insets = new Insets(4, 4, 4, 4);
      cons1.gridx = 0;
      cons1.gridy++;
      mainImagePanel.add(leftPanel2, cons1);
      cons1.gridx++;
      cons1.weightx = 0.0f;
      cons1.weighty = 0.0f;
      mainImagePanel.add(rightPanel3, cons1);
      
      //  Define tabbed main pane
      if (config.useAiSupport()) {
        mainPanel.add(messages.getString("aiDialogTabText"), mainTextPanel);
      }
      if (config.useAiImgSupport()) {
        mainPanel.add(messages.getString("aiDialogTabImages"), mainImagePanel);
      }
      if (mainPanelIndex >= 0 && mainPanelIndex < mainPanel.getTabCount()) {
        mainPanel.setSelectedIndex(mainPanelIndex);
      }
/*
      //  Define general button panel
      JPanel generalButtonPanel = new JPanel();
      generalButtonPanel.setLayout(new GridBagLayout());
      GridBagConstraints cons3 = new GridBagConstraints();
      cons3.insets = new Insets(4, 4, 4, 4);
      cons3.gridx = 0;
      cons3.gridy = 0;
      cons3.anchor = GridBagConstraints.WEST;
//      cons3.fill = GridBagConstraints.HORIZONTAL;
      cons3.weightx = 1.0f;
      cons3.weighty = 0.0f;
      generalButtonPanel.add(help, cons3);
      cons3.anchor = GridBagConstraints.EAST;
      cons3.gridx++;
      generalButtonPanel.add(close, cons3);
*/     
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
      GridBagConstraints cons = new GridBagConstraints();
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
//      contentPane.add(generalButtonPanel, cons);
//      cons.gridy++;
      contentPane.add(checkProgressPanel, cons);
      
      WtGeneralTools.installDefaultTextContextMenus(dialog, textContextMenuInstance);
      
      removeTmpFiles();

      if (debugModeTm) {
        long runTime = System.currentTimeMillis() - startTime;
//        if (runTime > OfficeTools.TIME_TOLERANCE) {
          WtMessageHandler.printToLogFile("WtAiDialog: Time to initialise panels: " + runTime);
//        }
          startTime = System.currentTimeMillis();
      }
      if (inf.canceled()) {
        return;
      }

      dialog.pack();
      // center on screen:
      Dimension screenSize = Toolkit.getDefaultToolkit().getScreenSize();
      Dimension frameSize = new Dimension(dialogWidth, dialogHeight);
      dialog.setSize(frameSize);
      dialog.setLocation(screenSize.width / 2 - frameSize.width / 2,
          screenSize.height / 2 - frameSize.height / 2);
      dialog.setLocationByPlatform(true);
      
      ToolTipManager.sharedInstance().setDismissDelay(30000);
      if (debugModeTm) {
        long runTime = System.currentTimeMillis() - startTime;
//        if (runTime > OfficeTools.TIME_TOLERANCE) {
          WtMessageHandler.printToLogFile("WtAiDialog: Time to initialise dialog size: " + runTime);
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
      WtMessageHandler.printToLogFile("WtAiDialog: show: start");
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
    if (config.useAiImgSupport() && currentDocument.getDocumentType() == DocumentType.WRITER) {
      if (getTextImage() && config.useAiSupport()) {
        mainPanel.setSelectedIndex(1);
      } else {
        mainPanel.setSelectedIndex(0);
        setText();
      }
    }
    setButtonState(true);
  }
  
  public void toFront() throws Throwable {
    setButtonState(true);
    dialog.setVisible(true);
    dialog.toFront();
  }

  /**
   * Get the current document
   * Wait until it is initialized (by LO/OO)
   */
  private WtSingleDocument getCurrentDocument() throws Throwable {
    WtSingleDocument currentDocument = documents.getCurrentDocument();
    if (currentDocument == null || (currentDocument.getDocumentType() != DocumentType.WRITER 
        && currentDocument.getDocumentType() != DocumentType.IMPRESS)) {
      return null;
    }
    documentType = currentDocument.getDocumentType();
    return currentDocument;
  }

  /**
   * Initialize the cursor / define the range for check
   * @throws Throwable 
   */
  private void setText() throws Throwable {
    if (currentDocument.getDocumentType() == DocumentType.WRITER) {
      XComponent xComponent = currentDocument.getXComponent();
      WtViewCursorTools viewCursor = new WtViewCursorTools(xComponent);
      TextParagraph tPara = viewCursor.getViewCursorParagraph();
      WtDocumentCache docCache = currentDocument.getDocumentCache();
      paraText = docCache.getTextParagraph(tPara);
      translText = paraText;
      locale = docCache.getTextParagraphLocale(tPara);
      paragraph.setText(paraText);
      translationText.setText(paraText);
    } else {
      XComponent xComponent = currentDocument.getXComponent();
      paraText = "";
      locale = WtOfficeDrawTools.getDocumentLocale(xComponent);
      paragraph.setText(paraText);
    }
  }
  
  /**
   * Initialize the cursor / define the range for check
   * @throws Throwable 
   */
  private void setChapterText() throws Throwable {
    if (currentDocument.getDocumentType() == DocumentType.WRITER) {
      XComponent xComponent = currentDocument.getXComponent();
      WtViewCursorTools viewCursor = new WtViewCursorTools(xComponent);
      TextParagraph tPara = viewCursor.getViewCursorParagraph();
      WtDocumentCache docCache = currentDocument.getDocumentCache();
      paraText = docCache.getTextParagraph(tPara);
      locale = docCache.getTextParagraphLocale(tPara);
      boolean useQueue = currentDocument.getMultiDocumentsHandler().getConfiguration().useTextLevelQueue();
      int startPos = docCache.getStartOfParaCheck(tPara, -1, false, useQueue, true);
      int endPos = tPara.number;
//      int endPos = docCache.getEndOfParaCheck(tPara, -1, false, useQueue, true);
      for (int i = endPos - 1; i >= startPos; i--) {
        tPara = new TextParagraph(WtDocumentCache.CURSOR_TYPE_TEXT, i);
        String pText = docCache.getTextParagraph(tPara);
        if (pText.length() + paraText.length() > WtAiRemote.MAX_TEXT_LENGTH) {
          break;
        }
        if (instructionPanel.getSelectedIndex() == 0) {
          paraText = pText + WtOfficeTools.SINGLE_END_OF_PARAGRAPH + paraText;
        } else {
          translText = pText + WtOfficeTools.SINGLE_END_OF_PARAGRAPH + translText;
        }
      }
      if (instructionPanel.getSelectedIndex() == 0) {
        paragraph.setText(paraText);
      } else {
        translationText.setText(translText);
      }
    } else {
      XComponent xComponent = currentDocument.getXComponent();
      paraText = "";
      locale = WtOfficeDrawTools.getDocumentLocale(xComponent);
      paragraph.setText(paraText);
    }
  }

  /**
   * Initial button state
   */
  private void setAtWorkState(boolean work) {
    try {
      checkProgress.setStringPainted(false);
      checkProgress.setIndeterminate(work);
      if (!work) {
        checkProgress.setStringPainted(true);
        checkProgress.setValue(100);
      }
      atWork = work;
    } catch (Throwable e) {
      WtMessageHandler.showError(e);
    }
  }
  
  /**
   * Is one image reference Image
   */
  private boolean isReferenceImage() {
    try {
      for (int i = 0; i < images.size(); i++) {
        if (images.get(i).isReferenceImage) {
          return true;
        }
      }
    } catch (Throwable e) {
      WtMessageHandler.showError(e);
    }
    return false;
  }
  
  /**
   * Initial button state
   */
  private void setButtonState(boolean enabled) {
    try {
      boolean isImpress = documentType == DocumentType.IMPRESS;
      boolean isdirectInst = instructionPanel.getSelectedIndex() == 2;
      boolean isTranslation = instructionPanel.getSelectedIndex() == 1;
      boolean noParaText = !isdirectInst && (paraText == null || paraText.isEmpty());
      boolean noInstText = !isdirectInst && (instText == null || instText.isEmpty());
      boolean noTrlaText = !isTranslation || (translationText.getText() == null || translationText.getText().isEmpty());
      boolean noResultText = resultText == null || resultText.isEmpty();
      String directInst = directInstruction.getText();
      boolean noDirectInst = isdirectInst && (directInst == null || directInst.isEmpty());
      instruction.setEnabled(enabled);
      paragraph.setEnabled(enabled);
      result.setEnabled(enabled);
      if (isTranslation) {
        execute.setVisible(false);
        translate.setVisible(true);
        translate.setEnabled(noTrlaText ? false : enabled);
      } else {
        execute.setVisible(true);
        translate.setVisible(false);
        execute.setEnabled(noInstText && noDirectInst ? false : enabled);
      }
      copyResult.setEnabled(isdirectInst || noResultText ? false : enabled);
      reset.setEnabled(isImpress ? false : enabled);
      loadChapter.setEnabled(isImpress ? false : enabled);
      clear.setEnabled(isdirectInst || noParaText ? false : enabled);
      undo.setEnabled(saveText == null ? false : enabled);
      createImage.setEnabled((noParaText && noDirectInst) || !config.useAiImgSupport() ? false : enabled);
      overrideParagraph.setEnabled(noResultText || isImpress ? false : enabled);
      addToParagraph.setEnabled(noResultText ? false : enabled);
      help.setEnabled(enabled);
      close.setEnabled(true);
      helpImg.setEnabled(enabled);
      closeImg.setEnabled(true);
      imageWidthValueField.setEnabled(enabled);
      imageHeightValueField.setEnabled(enabled);
      imageNumberValueField.setEnabled(enabled);
      temperatureSlider.setEnabled(enabled);
      stepSlider.setEnabled(enabled);
  
      String instructionText = imgInstruction.getText();
      boolean noImgInst = instructionText == null || instructionText.isEmpty();
      imgInstruction.setEnabled(enabled);
      exclude.setEnabled(enabled);
      imageTabs.setEnabled(enabled);
      loadImage.setEnabled(enabled);
      clipboardImage.setEnabled(readImageFromClipboard() == null ? false : enabled);
      translateFirst.setEnabled(noImgInst ? false : enabled);
      changeImage.setEnabled(noImgInst || imageNumber > 1 || isReferenceImage() ? false : enabled);
      newImage.setEnabled(noImgInst ? false : enabled);
      removeImage.setEnabled(images.isEmpty() ? false : enabled);
      removeAllImages.setEnabled(images.isEmpty() ? false : enabled);
      saveImage.setEnabled(images.isEmpty() ? false : enabled);
      insertImage.setEnabled(images.isEmpty() ? false : enabled);
      referenceImage.setEnabled(images.isEmpty() ? false : enabled);
      for (int i = 0; i < images.size(); i++) {
        images.get(i).frame.setEnabled(enabled);
      }
      
//      contentPane.setEnabled(enabled);
      contentPane.revalidate();
      contentPane.repaint();
//      dialog.setEnabled(enabled);
    } catch (Throwable e) {
      WtMessageHandler.showError(e);
    }
  }
  
  /**
   * execute AI request for text
   */
  private void createText() {
    try {
      setAtWorkState(true);
      setButtonState(false);
      if (!documents.isEnoughHeapSpace()) {
        closeDialog();
        return;
      }
      if (debugMode) {
        WtMessageHandler.printToLogFile("WtAiDialog: createText: start AI request");
      }
      String text;
      String instructionText;
      if (instructionPanel.getSelectedIndex() == 0) {
        instText = instText.trim();
        if (instText == null || instText.isEmpty()) {
          return;
        }
        int n = instructionList.indexOf(instText);
        if (n >= 0 && n < systemInstructionList.size()) {
          instructionText = WtAiRemote.getInstruction(systemInstructionList.get(n), locale);
          instructionIndex = n;
        } else {
          instructionIndex = systemInstructionList.size();
          instructionText = instText;
          if (instructionList.contains(instText)) {
            instructionList.remove(instText);
          }
          instructionList.add(instructionIndex, instText);
          if (instructionList.size() > MAX_INSTRUCTIONS) {
            instructionList.remove(instructionList.size() - 1);
          }
          setInstructionItemsFromList();
          writeInstructions(instructionList);
        }
        text = paragraph.getText();
      } else {
        instructionText = "";
        text = directInstruction.getText().trim();
        if (text == null || text.isEmpty()) {
          return;
        }
      }
      WtAiRemote aiRemote = new WtAiRemote(documents, config);
      activeRemote = aiRemote;
      if (debugMode) {
        WtMessageHandler.printToLogFile("WtAiDialog: createText: instruction: " + instText + ", text: " + text);
      }
      if (locale == null) {
        locale = WtOfficeTools.getCursorLocale(documents.getContext());
      }
      String output = aiRemote.runInstruction(instructionText, text, temperature, 0, locale, false, true);
      if (debugMode) {
        WtMessageHandler.printToLogFile("WtAiDialog: createText: output: " + output);
      }
      if (output == null) {
        return;   // failed or cancelled; the dialog is released in finally
      }
      instruction.setSelectedIndex(instructionIndex);
      result.setEnabled(true);
      result.setText(output);
      resultText = output;
    } catch (Throwable t) {
      WtMessageHandler.showError(t);
      closeDialog();
    } finally {
      activeRemote = null;
      setAtWorkState(false);
      setButtonState(true);
    }
  }

  /**
   * Start translation
   */
  private void translate() {
    try {
      setAtWorkState(true);
      setButtonState(false);
      if (!documents.isEnoughHeapSpace()) {
        closeDialog();
        return;
      }
      if (debugMode) {
        WtMessageHandler.printToLogFile("AiDialog: translate: start AI request");
      }
      if (selectedLang != null) {
        translLocale = WtGeneralTools.getLocalForFullName(selectedLang);
        String instruction = WtAiTranslateDocument.TRANSLATE_INSTRUCTION + translLocale.Language + WtAiTranslateDocument.TRANSLATE_INSTRUCTION_POST;
        WtAiRemote aiRemote = new WtAiRemote(documents, config);
        activeRemote = aiRemote;
        String text = translationText.getText();
        if (debugMode) {
          WtMessageHandler.printToLogFile("WtAiDialog: createText: instruction: " + instText + ", text: " + text);
        }
        String output = aiRemote.runInstruction(instruction, text, temperature, 1, translLocale, true, true);
        if (output == null) {
          return;   // failed or cancelled; the dialog is released in finally
        }
        result.setEnabled(true);
        result.setText(output);
        resultText = output;
      } else {
        translLocale = null;
        WtMessageHandler.printToLogFile("Translation locale: null");
      }
    } catch (Throwable t) {
      WtMessageHandler.showError(t);
      closeDialog();
    } finally {
      activeRemote = null;
      setAtWorkState(false);
      setButtonState(true);
    }
  }
  
  /**
   * get reference images
   * @throws Throwable 
   */
  
  private List<String> getReferenceImages() throws Throwable {
    List<String> refImages = new ArrayList<>();
    int n = 0;
    for (int i = 0; i < images.size(); i++) {
      if (images.get(i).isReferenceImage) {
        File dir = WtOfficeTools.getCacheDir();
        File tmpFile = new File(dir, TEMP_IMAGE_FILE_NAME + n + TEMP_IMAGE_FILE_EXT);
        saveImage(tmpFile);
        n++;
        refImages.add(tmpFile.getAbsolutePath());
      }
    }
    if (refImages.isEmpty()) {
      return null;
    }
    return refImages;
  }

  /**
   * execute AI request for image
   */
  private void createImage() {
    try {
      if (!documents.isEnoughHeapSpace()) {
        closeDialog();
        return;
      }
      setAtWorkState(true);
      setButtonState(true);
      if (debugMode) {
        WtMessageHandler.printToLogFile("AiDialog: execute image: start AI request");
      }
      imgInstText = imgInstruction.getText();
      String excludeText = exclude.getText();
      if (excludeText == null) {
        excludeText = "";
      }
      if (debugMode) {
        WtMessageHandler.printToLogFile("AiParagraphChanging: runInstruction: instruction: " 
              + imgInstText + ", exclude: " + excludeText);
      }
      imageWidthValueField.setText("" + imageWidth);
      imageHeightValueField.setText("" + imageHeight);
      imageNumberValueField.setText("" + imageNumber);
      List<String> refFiles = getReferenceImages();
      setAtWorkState(true);
      setButtonState(false);
      WtAiRemote aiRemote = new WtAiRemote(documents, config);
      activeRemote = aiRemote;
      urlStrings = aiRemote.runImgInstruction(imgInstText, excludeText, refFiles, step, imageNumber > 1 ? 0 : seed, imageNumber, 
          imageHeight, imageWidth, true);
      if (urlStrings != null) {
        for (int i = 0; i < urlStrings.size(); i++) {
          String urlString = urlStrings.get(i);
          if (debugMode) {
            WtMessageHandler.printToLogFile("AiParagraphChanging: runAiChangeOnParagraph: url: " + urlString);
          }
          JLabel imageFrame = new JLabel();
          imageFrame.setComponentPopupMenu(new WtAiImagePopupMenu());
          imageFrame.setSize(imageWidth, imageHeight);
          imageFrame.setComponentPopupMenu(new WtAiImagePopupMenu());
          String tabTitle = imgInstText;
          tabTitle = makeTabTitle(tabTitle);
          BufferedImage img = getImageFromUrl(urlString);
          if (img == null) {
            continue;   // error is already shown
          }
          images.add(new WtAiImage(img, tabTitle, imageFrame, false));
          setImageSize(images.get(images.size() - 1));
          imageTabs.addTab(tabTitle, imageFrame);
          imageTabs.setTabComponentAt(imageTabs.getTabCount() - 1, new ClosableTabComponent(imageTabs));
          imageTabs.setBackground(null);
          imageTabs.setSelectedIndex(imageTabs.getTabCount() - 1);
          dialog.revalidate();
        }
        setImagesSize();
      } else {
        WtMessageHandler.showMessage("Image creation failed. No image returned from AI service");
      }
    } catch (Throwable t) {
      WtMessageHandler.showError(t);
      closeDialog();
    } finally {
      activeRemote = null;
      setAtWorkState(false);
      setButtonState(true);
    }
  }
  
  /**
   * Set the size of all images
   */
    private void setImagesSize() {
      try {
        for (int n = 0; n < images.size(); n++) {
          setImageSize(images.get(n));
        }
      } catch (Throwable e) {
        WtMessageHandler.showError(e);
      }
    }

    /**
     * Set the size of one image  
     */
      private void setImageSize(WtAiImage image) {
        try {
          ImageIcon imageIcon = new ImageIcon(image.image);
          float factor = (float)image.height / (float)image.width;
          int height;
          int width;
          JLabel imageFrame = image.frame;
          imageFrame.setComponentPopupMenu(new WtAiImagePopupMenu());

          if (imageFrame.getHeight() < imageFrame.getWidth() * factor) {
            height = imageFrame.getHeight();
            width = (int) (imageFrame.getHeight() / factor);
          } else {
            height = (int) (imageFrame.getWidth() * factor);
            width = imageFrame.getWidth();
          }
          if (height > image.height) {
            height = image.height;
            width = (int) (image.height / factor);
          } else if (width > image.width) {
            width = image.width;
            height = (int) (image.width * factor);
          }
          
          if (debugMode) {
            WtMessageHandler.printToLogFile("CheckDialog: setImageSize: width: " + width + ", heigth: " + height 
                + " factor: " + factor + " imageFrame.getWidth(): " + imageFrame.getWidth() 
                + " imageFrame.getHeight(): " + imageFrame.getHeight());
          }
          imageIcon.setImage(imageIcon.getImage().getScaledInstance(width, height,Image.SCALE_DEFAULT));
          imageFrame.setIcon(imageIcon);
          imageFrame.setMaximumSize(new Dimension(width, height));
        } catch (Throwable e) {
          WtMessageHandler.showError(e);
        }
      }

  /**
   * Actions of buttons
   */
  @Override
  public void actionPerformed(ActionEvent action) {
    if (atWork && "close".equals(action.getActionCommand())) {
      closeDialog();   // a running request is cancelled
      return;
    }
    if (!atWork) {
      try {
        if (debugMode) {
          WtMessageHandler.printToLogFile("CheckDialog: actionPerformed: Action: " + action.getActionCommand());
        }
        if (action.getActionCommand().equals("close")) {
          closeDialog();
        } else if (action.getActionCommand().equals("help")) {
          help();
          setButtonState(true);
        } else if (action.getActionCommand().equals("copyResult")) {
          copyResult();
          setButtonState(true);
        } else if (action.getActionCommand().equals("reset")) {
          resetText();
          setButtonState(true);
        } else if (action.getActionCommand().equals("loadChapter")) {
          loadChapter();
          setButtonState(true);
        } else if (action.getActionCommand().equals("clear")) {
          clearText();
          setButtonState(true);
        } else if (action.getActionCommand().equals("undo")) {
          undo();
          setButtonState(true);
        } else if (action.getActionCommand().equals("overrideParagraph")) {
          writeToParagraph(true);
          setButtonState(true);
        } else if (action.getActionCommand().equals("addToParagraph")) {
          writeToParagraph(false);
          setButtonState(true);
        } else if (action.getActionCommand().equals("saveImage")) {
          saveImage();
          setButtonState(true);
        } else if (action.getActionCommand().equals("loadImage")) {
          loadImage();
          setButtonState(true);
        } else if (action.getActionCommand().equals("clipboardImage")) {
          clipboardImage();
          setButtonState(true);
        } else if (action.getActionCommand().equals("insertImage")) {
          insertImage();
          setButtonState(true);
        } else if (action.getActionCommand().equals("removeImage")) {
          removeImage();
          setButtonState(true);
        } else if (action.getActionCommand().equals("removeAllImages")) {
          removeAllImages();
          setButtonState(true);
        } else {
          Thread t = new Thread(new Runnable() {
            public void run() {
              try {
                if (action.getActionCommand().equals("execute")) {
                  createText();
                } else if (action.getActionCommand().equals("translate")) {
                  translate();
                } else if (action.getActionCommand().equals("translateFirst")) {
                  translateTextBeforeCreateImage();
                } else if (action.getActionCommand().equals("createImage")) {
                  createImageFromText();
                } else if (action.getActionCommand().equals("changeImage")) {
                  createImage();
                } else if (action.getActionCommand().equals("newImage")) {
                  seed = randomInteger();
                  createImage();
                } else {
                  WtMessageHandler.showMessage("Action '" + action.getActionCommand() + "' not supported");
                }
              } catch (Throwable e) {
                WtMessageHandler.showError(e);
                closeDialog();
              }
            }
          });
          t.start();
        }
      } catch (Throwable e) {
        WtMessageHandler.showError(e);
        closeDialog();
      }
    }
  }
  
  private void copyResult() throws Throwable {
    if (instructionPanel.getSelectedIndex() == 0) {
      saveText = paraText;
      saveResult = resultText;
      paraText = resultText;
      paragraph.setText(paraText);
    } else if (instructionPanel.getSelectedIndex() == 1) {
      translText = resultText;
      translationText.setText(translText);
    }
  }

  private void resetText() throws Throwable {
    if (instructionPanel.getSelectedIndex() < 2) {
      saveText = paraText;
      saveResult = resultText;
      setText();
    } else {
      directInstruction.setText("");
    }
    setButtonState(true);
  }

  private void loadChapter() throws Throwable {
    if (instructionPanel.getSelectedIndex() < 2) {
      saveText = paraText;
      saveResult = resultText;
      setChapterText();
    } else {
      directInstruction.setText("");
    }
    setButtonState(true);
  }

  private void clearText() throws Throwable {
    if (instructionPanel.getSelectedIndex() == 0) {
      saveText = paraText;
      saveResult = resultText;
      paraText = "";
      paragraph.setText(paraText);
    } if (instructionPanel.getSelectedIndex() == 1) {
      translText = "";
      translationText.setText(translText);
    } else {
      directInstruction.setText("");
    }
    setButtonState(true);
  }

  private void undo() throws Throwable {
    if (saveText != null && instructionPanel.getSelectedIndex() == 0) {
      paraText = saveText;
      resultText = saveResult;
      saveText = null;
      paragraph.setText(paraText);
      result.setText(resultText);
      setButtonState(true);
    }
  }
  
  private void help() throws Throwable {
    if (mainPanel.getSelectedComponent() == mainTextPanel) {
      WtGeneralTools.openURL(WtOfficeTools.getUrl("AiDialogText"));
    } else {
      WtGeneralTools.openURL(WtOfficeTools.getUrl("AiDialogImage"));
    }
  }

  private void createImageFromText() throws Throwable {
    String text = result.getText();
    if (text == null || text.trim().isEmpty()) {
      text = instructionPanel.getSelectedIndex() == 0 ? paragraph.getText() : directInstruction.getText();
    }
    createImageAfterTranslation(text, null);
  }

  private void translateTextBeforeCreateImage() throws Throwable {
    String text = imgInstruction.getText();
    String ExclText = exclude.getText();
    createImageAfterTranslation(text, ExclText);
  }

  private void createImageAfterTranslation(String text, String exclText) throws Throwable {
    String orgText = text;
    String orgExcl= exclText;
    if (locale != null && locale.Language != null && !locale.Language.equals("en")) {
      try {
        setAtWorkState(true);
        setButtonState(false);
        WtAiRemote aiRemote = new WtAiRemote(documents, config);
        activeRemote = aiRemote;
        text = aiRemote.runInstruction(TRANSLATE_INSTRUCTION, text, 0, 0, locale, true, true);
        if (exclText != null && !exclText.trim().isEmpty()) {
          exclText = aiRemote.runInstruction(TRANSLATE_INSTRUCTION, exclText, 0, 0, locale, true, true);
        }
      } finally {
        activeRemote = null;
        // always release the dialog (otherwise it stays blocked if the translation fails)
        setAtWorkState(false);
        setButtonState(true);
      }
    }
    if (text == null || text.trim().isEmpty()) {
      return;
    }
    setButtonState(true);
    mainPanel.setSelectedComponent(mainImagePanel);
    String parsedText = text.replace("\n", " ").replace("\r", " ").replace("\t", " ");
    parsedText = WtAiRemote.removeSurroundingQuotes(parsedText, orgText);
    imgInstruction.setText(parsedText);
    imgInstText = parsedText;
    if (exclText != null && !exclText.trim().isEmpty()) {
      parsedText = WtAiRemote.removeSurroundingQuotes(parsedText, orgExcl);
      exclude.setText(parsedText);
    } else {
      exclude.setText("");
    }
    createImage();
  }

  private void writeToParagraph(boolean override) throws Throwable {
    if (documentType == DocumentType.WRITER) {
      WtAiParagraphChanging.insertText(resultText, currentDocument.getXComponent(), override);
    } else {
      WtOfficeGraphicTools.insertDrawText(resultText, 256, 128, currentDocument.getXComponent());
    }
  }

  private void setInstructionItemsFromList() throws Throwable {
    instruction.removeAllItems();
    for (String instr : instructionList) {
      instruction.addItem(instr);
    }
  }
  
  private List<String> readInstructions() throws Throwable {
    List<String> instructions = new ArrayList<>();
    String dir = WtOfficeTools.getWtConfigDir().getAbsolutePath();
    File file = new File(dir, AI_SYSTEM_INSTRUCTION_FILE_NAME);
    if (file.canRead() && file.isFile()) {
      BufferedReader in = null;
      try {
        in = new BufferedReader(new FileReader(file.getAbsoluteFile()));
        String row = null;
        while ((row = in.readLine()) != null) {
          String parts[] = row.split("#");
          row = parts[0].trim();
          if (!row.isEmpty()) {
            parts = row.split("\\|");
            if (parts.length == 2 && !parts[0].isBlank() && !parts[1].isBlank()) {
              instructions.add(parts[0].trim());
              systemInstructionList.add(parts[0].trim());
            }
          }
        }
      } catch (Throwable e) {
        WtMessageHandler.showError(e);
      } finally {
        if (in != null)
          try {
              in.close();
          } catch (IOException e) {
          }
      }
    }
    file = new File(dir, AI_TEMP_INSTRUCTION_FILE_NAME);
    if (!file.canRead() || !file.isFile()) {
      return instructions;
    }
    BufferedReader in = null;
    try {
      in = new BufferedReader(new FileReader(file.getAbsoluteFile()));
      String row = null;
      int n = 0;
      while ((row = in.readLine()) != null) {
        row = row.trim();
        if (!row.isEmpty() && !instructions.contains(row)) {
          instructions.add(row);
          n++;
          if (n > MAX_INSTRUCTIONS) {
            break;
          }
        }
      }
    } catch (Throwable e) {
      WtMessageHandler.showError(e);
    } finally {
      if (in != null)
        try {
            in.close();
        } catch (IOException e) {
        }
    }
    return instructions;
  }

  private void writeInstructions(List<String> instructions) throws Throwable {
    String dir = WtOfficeTools.getWtConfigDir().getAbsolutePath();
    File file = new File(dir, AI_TEMP_INSTRUCTION_FILE_NAME);
    PrintWriter pWriter = null;
    try {
      pWriter = new PrintWriter(new FileWriter(file.getAbsoluteFile()));
      for (int i = systemInstructionList.size(); i < instructions.size(); i++) {
        pWriter.println(instructions.get(i));
      }
    } catch (Throwable e) {
      WtMessageHandler.showError(e);
    } finally {
      if (pWriter != null) {
        pWriter.flush();
        pWriter.close();
      }
    }
  }
  
  /**
   * remove tmp files
   */
  
  private void removeTmpFiles() {
    try {
      File dir = WtOfficeTools.getCacheDir();
      for (int i = 0; i < TMP_IMG_MAX; i++) {
        File tmpFile = new File(dir, TEMP_IMAGE_FILE_NAME + i + TEMP_IMAGE_FILE_EXT);
        if (tmpFile.exists()) {
          tmpFile.delete();
        }
      }
    } catch (Throwable e) {
      WtMessageHandler.showError(e);
    }
  }

  /**
   * closes the dialog
   */
  public void closeDialog() {
    WtAiRemote remote = activeRemote;
    if (remote != null) {
      remote.cancel();   // end a running AI request, the dialog must not wait for it
    }
    savePropertiesToFile();
    removeTmpFiles();
    dialog.setVisible(false);
    WtAiParagraphChanging.setCloseAiDialog();
    if (debugMode) {
      WtMessageHandler.printToLogFile("AiDialog: closeDialog: Close AI Dialog");
    }
    atWork = false;
  }
  
  private BufferedImage getImageFromUrl(String urlString) {
    try {
      URL url = new URL(urlString);
      java.net.URLConnection conn = url.openConnection();
      conn.setConnectTimeout(IMAGE_CONNECT_TIMEOUT);
      conn.setReadTimeout(IMAGE_READ_TIMEOUT);
      try (java.io.InputStream in = conn.getInputStream()) {
        return ImageIO.read(in);
      }
    } catch (Throwable e) {
      WtMessageHandler.showError(e);
      return null;
    }
    
  }
  
  private BufferedImage getImageFromFile(File imageFile) {
    try {
       return ImageIO.read(imageFile);
    } catch (Throwable e) {
      WtMessageHandler.showError(e);
      return null;
    }
  }
  
  private static int randomInteger() {
    return (int) (Math.random() * Integer.MAX_VALUE);
  }
  
  private boolean tabTitleExists(String title) {
    for (int i = 0; i < images.size(); i++) {
      if (images.get(i).title.equals(title)) {
        return true;
      }
    }
    return false;
  }
  
  private String makeTabTitle(String title) {
    if (title.length() > 5) {
      title = title.substring(0, 5) + "...";
    }
    int n = 1;
    String newTitle = title + " (" + n + ")";
    while (tabTitleExists(newTitle)) {
      n++;
      newTitle = title + " (" + n + ")";
    }
    return newTitle;
  }
  
  private void loadImage() throws Throwable {
    JFileChooser fileChooser = new JFileChooser();
    fileChooser.setDialogTitle(messages.getString("aiDialogImgLoadTitle"));
    if (fileToLoad != null) {
      fileChooser.setSelectedFile(fileToLoad);
    }
    int userSelection = fileChooser.showOpenDialog(fileChooser);
     
    if (userSelection == JFileChooser.APPROVE_OPTION) {
      fileToLoad = fileChooser.getSelectedFile();
      BufferedImage bImage = getImageFromFile(fileToLoad);
      String tabTitle = fileToLoad.getName();
      addImageToTab(bImage, tabTitle);
    }
  }
  
  private void clipboardImage() throws Throwable {
    BufferedImage bImage = readImageFromClipboard();
    String tabTitle = "Clipboard";
    addImageToTab(bImage, tabTitle);
  }
  
  private boolean getTextImage() throws Throwable {
    BufferedImage bImage = WtOfficeGraphicTools.readSelectedImage(documents.getContext());
    if (bImage == null) {
      return false;
    }
    String tabTitle = "textImage";
    addImageToTab(bImage, tabTitle);
    return true;
  }
/*  
  private boolean isTextImageSelected() throws Throwable {
    return WtOfficeGraphicTools.readSelectedImage(documents.getContext()) != null;
  }
*/  
  private void addImageToTab(BufferedImage bImage, String tabTitle) throws Throwable {
    if (bImage != null) {
      JLabel imageFrame = new JLabel();
      imageFrame.setComponentPopupMenu(new WtAiImagePopupMenu());
      imageFrame.setSize(bImage.getWidth(), bImage.getHeight());
      imageHeight = bImage.getHeight();
      imageHeightValueField.setText("" + imageHeight);
      imageWidth = bImage.getWidth();
      imageWidthValueField.setText("" + imageWidth);
      tabTitle = makeTabTitle(tabTitle);
      images.add(new WtAiImage(bImage, tabTitle, imageFrame, true));
      setImageSize(images.get(images.size() - 1));
      imageTabs.addTab(tabTitle, imageFrame);
      imageTabs.setTabComponentAt(imageTabs.getTabCount() - 1, new ClosableTabComponent(imageTabs));
      imageTabs.setBackground(null);
      imageTabs.setSelectedIndex(imageTabs.getTabCount() - 1);
      dialog.revalidate();
      setImagesSize();
    }
  }
  
  private void saveImage() throws Throwable {
    JFileChooser fileChooser = new JFileChooser();
    fileChooser.setDialogTitle(messages.getString("aiDialogImgSaveTitle"));
    if (fileToSave != null) {
      fileChooser.setSelectedFile(fileToSave);
    }
    int userSelection = fileChooser.showSaveDialog(dialog);
     
    if (userSelection == JFileChooser.APPROVE_OPTION) {
      fileToSave = fileChooser.getSelectedFile();
      saveImage(fileToSave);
    }
  }
  
  private void saveImage(File file) throws Throwable {
    try {
      String name = file.getName();
      String extension = name.substring(name.lastIndexOf('.') + 1);
      if (!extension.equals("png") && !extension.equals("jpg") && !extension.equals("gif")) {
        WtMessageHandler.showMessage(messages.getString("aiDialogImgSaveErrorMsg"));
        return;
      }
      int n = imageTabs.getSelectedIndex();
      ImageIO.write(images.get(n).image, extension, file);
    } catch (IOException e) {
      WtMessageHandler.showError(e);
    }
  }
  
  private void insertImage() throws Throwable {
    File dir = WtOfficeTools.getCacheDir();
    File tmpFile = new File(dir, TEMP_IMAGE_FILE_NAME + "0" + TEMP_IMAGE_FILE_EXT);
    saveImage(tmpFile);
    if (documentType == DocumentType.IMPRESS) {
      WtOfficeGraphicTools.insertGraphicInImpress(tmpFile.getAbsolutePath(), imageHeight, imageWidth,
        currentDocument.getXComponent(), documents.getContext());
    } else {
      WtOfficeGraphicTools.insertGraphic(tmpFile.getAbsolutePath(), imageHeight, imageWidth, 
        currentDocument.getXComponent(), documents.getContext());
    }
  }
  
  private BufferedImage readImageFromClipboard() throws Exception {
    Clipboard cb = Toolkit.getDefaultToolkit().getSystemClipboard();

    // Default
    if (cb.isDataFlavorAvailable(DataFlavor.imageFlavor)) {
        return (BufferedImage) cb.getData(DataFlavor.imageFlavor);
    }

    // Fallback: read any image/*-Flavor, as InputStream (e.g. image/png)
    for (DataFlavor f : cb.getAvailableDataFlavors()) {
        if ("image".equals(f.getPrimaryType())
                && InputStream.class.isAssignableFrom(f.getRepresentationClass())) {
            try (InputStream in = (InputStream) cb.getData(f)) {
                BufferedImage img = ImageIO.read(in);
                if (img != null) return img;
            }
        }
    }
    return null;
  }

  private void removeImage() throws Throwable {
    removeImage(-1);
  }
  
  private void removeImage(int n) throws Throwable {
    if (n < 0) {
      n = imageTabs.getSelectedIndex();
    }
    imageTabs.remove(n);
    images.remove(n);
    if (images.isEmpty()) {
      imageTabs.setBackground(Color.LIGHT_GRAY);
    } else {
      int index = imageTabs.getSelectedIndex();
      imageHeight = images.get(index).height;
      imageHeightValueField.setText("" + imageHeight);
      imageWidth = images.get(index).width;
      imageWidthValueField.setText("" + imageWidth);
    }
    setButtonState(true);
  }
  
  private void removeLeftImages() throws Throwable {
    removeImages(0, imageTabs.getSelectedIndex() - 1, -1);  
  }

  private void removeRightImages() throws Throwable {
    removeImages(imageTabs.getSelectedIndex() + 1, imageTabs.getTabCount() - 1, -1);  
  }

  private void removeOtherImages() throws Throwable {
    removeImages(0, imageTabs.getTabCount() - 1, imageTabs.getSelectedIndex());  
  }

  private void removeImages(int from, int to, int without) throws Throwable {
    for (int i = to; i >= from; i--) {
      if (i != without) {
        removeImage(i);
      }
    }
  }
  
  private void removeAllImages() throws Throwable {
    images.clear();
    imageTabs.removeAll();
    imageTabs.setBackground(Color.LIGHT_GRAY);
    setButtonState(true);
  }
  
  /**
   * returns an array of the translated names of the languages supported by LT
   */
  private String[] getPossibleLanguages() {
    try {
    List<String> languages = new ArrayList<>();
    for (Language lang : Languages.get()) {
      languages.add(WtGeneralTools.getFullNameOfLanguage(lang));
      if("English".equals(lang.getName())) {
        startLang = new String(WtGeneralTools.getFullNameOfLanguage(lang));
      }
    }
    languages.sort(null);
    return languages.toArray(new String[languages.size()]);
    } catch (Throwable t) {
      WtMessageHandler.showError(t);
      return new String[0];
    }
  }
  
  private void savePropertiesToFile() {
    try {
      Properties properties = new Properties();
      properties.setProperty("temperature", "" + temperature);
      properties.setProperty("seed", "" + seed);
      properties.setProperty("imageStep", "" + step);
      properties.setProperty("imageWidth", "" + imageWidth);
      properties.setProperty("imageHeight", "" + imageHeight);
      properties.setProperty("imageNumber", "" + imageNumber);
      properties.setProperty("imageInstruction", imgInstruction.getText());
      properties.setProperty("imageFileToSave", fileToSave == null ? "" : fileToSave.getAbsolutePath());
      properties.setProperty("imageFileToLoad", fileToLoad == null ? "" : fileToLoad.getAbsolutePath());
      properties.setProperty("MainPanelSelectedIndex", "" + mainPanel.getSelectedIndex());
      Dimension dialogSize = dialog.getSize();
      properties.setProperty("dialogWidth", "" + dialogSize.width);
      properties.setProperty("dialogHeight", "" + dialogSize.height);
      Point dialogLocation = dialog.getLocation();
      properties.setProperty("dialogLocationX", "" + dialogLocation.x);
      properties.setProperty("dialogLocationY", "" + dialogLocation.y);
      String dir = WtOfficeTools.getWtConfigDir().getAbsolutePath();
      File file = new File(dir, AI_DIALOG_FILE_NAME);
      FileOutputStream out = new FileOutputStream(file);
      properties.store(out, "AI Dialog Properties");
    } catch (Throwable e) {
      WtMessageHandler.showError(e);
    }
  }
  
  private void loadPropertiesFromFile() {
    try {
      Properties properties = new Properties();
      String dir = WtOfficeTools.getWtConfigDir().getAbsolutePath();
      File file = new File(dir, AI_DIALOG_FILE_NAME);
      if (!file.canRead() || !file.isFile()) {
        return;
      }
      FileInputStream in = new FileInputStream(file);
      properties.load(in);
      String temp = properties.getProperty("temperature");
      if (temp != null && !temp.isEmpty()) {
        temperature = Float.parseFloat(temp);
      }
      temp = properties.getProperty("seed");
      if (temp != null && !temp.isEmpty()) {
        seed = Integer.parseInt(temp);
      }
      temp = properties.getProperty("imageStep");
      if (temp != null && !temp.isEmpty()) {
        step = Integer.parseInt(temp);
      }
      temp = properties.getProperty("imageWidth");
      if (temp != null && !temp.isEmpty()) {
        imageWidth = Integer.parseInt(temp);
      }
      temp = properties.getProperty("imageHeight");
      if (temp != null && !temp.isEmpty()) {
        imageHeight = Integer.parseInt(temp);
      }
      temp = properties.getProperty("imageNumber");
      if (temp != null && !temp.isEmpty()) {
        imageNumber = Integer.parseInt(temp);
      }
      String imgInst = properties.getProperty("imageInstruction");
      if (imgInst != null && !imgInst.isEmpty()) {
        imgInstruction.setText(imgInst);
      }
      String fileToSavePath = properties.getProperty("imageFileToSave");
      if (fileToSavePath != null && !fileToSavePath.isEmpty()) {
        fileToSave = new File(fileToSavePath);
      }
      String fileToLoadPath = properties.getProperty("imageFileToLoad");
      if (fileToLoadPath != null && !fileToLoadPath.isEmpty()) {
        fileToLoad = new File(fileToLoadPath);
      }
      String strMainPanelIndex = properties.getProperty("MainPanelSelectedIndex");
      if (strMainPanelIndex != null && !strMainPanelIndex.isEmpty()) {
        mainPanelIndex = Integer.parseInt(strMainPanelIndex);
      }
      String strDialogWidth = properties.getProperty("dialogWidth");
      String strDialogHeight = properties.getProperty("dialogHeight");
      if (strDialogWidth != null && !strDialogWidth.isEmpty() 
          && strDialogHeight != null && !strDialogHeight.isEmpty()) {
        dialogWidth = Integer.parseInt(strDialogWidth);
        dialogHeight = Integer.parseInt(strDialogHeight);
      }
      String dialogLocationX = properties.getProperty("dialogLocationX");
      String dialogLocationY = properties.getProperty("dialogLocationY");
      if (dialogLocationX != null && !dialogLocationX.isEmpty() 
          && dialogLocationY != null && !dialogLocationY.isEmpty()) {
        dialogX = Integer.parseInt(dialogLocationX);
        dialogY = Integer.parseInt(dialogLocationY);
      }
    } catch (Throwable e) {
      WtMessageHandler.showError(e);
    }
  }

  private class WtAiTextContextMenu extends WtTextContextMenu {
    private static final long serialVersionUID = 1L;
    
    @Override
    public void actionPerformed(ActionEvent e) {
      super.actionPerformed(e);
      setButtonState(true);
    }
    
  }
  
  private class WtAiImage {
    public final BufferedImage image;
    public final String title;
    public final JLabel frame;
    public final int height;
    public final int width;
    public boolean isReferenceImage;
    
    public WtAiImage(BufferedImage image, String title, JLabel frame, boolean isReferenceImage) {
      this.image = image;
      this.title = title;
      this.frame = frame;
      this.height = image.getHeight();
      this.width = image.getWidth();
      this.isReferenceImage = isReferenceImage;
    }
  }
  
  private class ClosableTabComponent extends JPanel {

    private static final long serialVersionUID = 1L;

    public ClosableTabComponent(JTabbedPane pane) {
        super(new FlowLayout(FlowLayout.LEFT, 0, 0));
        setOpaque(false);

        // Always retrieve the title live from the TabbedPane
        JLabel label = new JLabel() {
          @Override
          public String getText() {
              int i = pane.indexOfTabComponent(ClosableTabComponent.this);
              return i >= 0 ? pane.getTitleAt(i) : null;
          }
        };
        label.setBorder(BorderFactory.createEmptyBorder(0, 0, 0, 6));
        add(label);

        JButton close = new JButton("×");
        close.setFont(close.getFont().deriveFont(Font.BOLD, 14f));
        close.setMargin(new Insets(0, 4, 0, 4));
        close.setBorderPainted(false);
        close.setContentAreaFilled(false);
        close.setFocusable(false);
        close.setToolTipText(messages.getString("aiDialogImgCloseTabButton"));
        close.addMouseListener(new MouseAdapter() {
          @Override public void mouseEntered(MouseEvent e) {
              close.setForeground(Color.RED);
          }
          @Override public void mouseExited(MouseEvent e) {
              close.setForeground(UIManager.getColor("Button.foreground"));
          }
        });
        close.addActionListener(e -> {
            int i = pane.indexOfTabComponent(this);
            if (i >= 0) {
              try {
                removeImage(i);
              } catch (Throwable e1) {
                WtMessageHandler.showError(e1);
              }
            }
        });
        add(close);

        // Forward mouse events from the label to the TabbedPane;
        // otherwise, the tab will not be selected when the title is clicked
        MouseAdapter forward = new MouseAdapter() {
          private void redispatch(MouseEvent e) {
              pane.dispatchEvent(SwingUtilities.convertMouseEvent(label, e, pane));
          }
          @Override public void mousePressed(MouseEvent e)  { redispatch(e); }
          @Override public void mouseReleased(MouseEvent e) { redispatch(e); }
          @Override public void mouseClicked(MouseEvent e)  { redispatch(e); }
        };
        label.addMouseListener(forward);
    }
  }
  
  private class WtAiImageTabPopupMenu extends JPopupMenu {
    private static final long serialVersionUID = 1L;
    
    public WtAiImageTabPopupMenu() {
      JMenuItem removeImageItem = new JMenuItem(messages.getString("aiDialogImgRemoveButton"));
      removeImageItem.addActionListener(new ActionListener() {
        @Override
        public void actionPerformed(ActionEvent e) {
          try {
            removeImage();
            setButtonState(true);
          } catch (Throwable t) {
            WtMessageHandler.showError(t);
          }
        }
      });
      add(removeImageItem);
      
      JMenuItem insertImageItem = new JMenuItem(messages.getString("aiDialogImgRemoveOtherButton"));
      insertImageItem.addActionListener(new ActionListener() {
        @Override
        public void actionPerformed(ActionEvent e) {
          try {
            removeOtherImages();
            setButtonState(true);
          } catch (Throwable t) {
            WtMessageHandler.showError(t);
          }
        }
      });
      add(insertImageItem);
      
      JMenuItem saveImageItem = new JMenuItem(messages.getString("aiDialogImgRemoveLeftButton"));
      saveImageItem.addActionListener(new ActionListener() {
        @Override
        public void actionPerformed(ActionEvent e) {
          try {
            removeLeftImages();
            setButtonState(true);
          } catch (Throwable t) {
            WtMessageHandler.showError(t);
          }
        }
      });
      add(saveImageItem);
      
      JMenuItem referenceImageItem = new JMenuItem(messages.getString("aiDialogImgRemoveRightButton"));
      referenceImageItem.addActionListener(new ActionListener() {
        @Override
        public void actionPerformed(ActionEvent e) {
          try {
            removeRightImages();
          } catch (Throwable t) {
            WtMessageHandler.showError(t);
          }
        }
      });
      add(referenceImageItem);
      
      JMenuItem removeAllImagesItem = new JMenuItem(messages.getString("aiDialogImgRemoveAllButton"));
      removeAllImagesItem.addActionListener(new ActionListener() {
        @Override
        public void actionPerformed(ActionEvent e) {
          try {
            removeAllImages();
            setButtonState(true);
          } catch (Throwable t) {
            WtMessageHandler.showError(t);
          }
        }
      });
      add(removeAllImagesItem);
    }
    
  }

  private class WtAiImagePopupMenu extends JPopupMenu {
    private static final long serialVersionUID = 1L;
    
    public WtAiImagePopupMenu() {
      JMenuItem insertImageItem = new JMenuItem(messages.getString("aiDialogImgInsertButton"));
      insertImageItem.addActionListener(new ActionListener() {
        @Override
        public void actionPerformed(ActionEvent e) {
          try {
            insertImage();
            setButtonState(true);
          } catch (Throwable t) {
            WtMessageHandler.showError(t);
          }
        }
      });
      add(insertImageItem);
      
      JMenuItem saveImageItem = new JMenuItem(messages.getString("aiDialogImgSaveButton"));
      saveImageItem.addActionListener(new ActionListener() {
        @Override
        public void actionPerformed(ActionEvent e) {
          try {
            saveImage();
            setButtonState(true);
          } catch (Throwable t) {
            WtMessageHandler.showError(t);
          }
        }
      });
      add(saveImageItem);
      
      JMenuItem referenceImageItem = new JMenuItem(messages.getString("aiDialogImgAsReferenceButton"));
      referenceImageItem.addActionListener(new ActionListener() {
        @Override
        public void actionPerformed(ActionEvent e) {
          try {
            if (referenceImage.isSelected()) {
              referenceImage.setSelected(false);
            } else {
              referenceImage.setSelected(true);
            }
          } catch (Throwable t) {
            WtMessageHandler.showError(t);
          }
        }
      });
      add(referenceImageItem);
      
      JMenuItem removeImageItem = new JMenuItem(messages.getString("aiDialogImgRemoveButton"));
      removeImageItem.addActionListener(new ActionListener() {
        @Override
        public void actionPerformed(ActionEvent e) {
          try {
            removeImage();
            setButtonState(true);
          } catch (Throwable t) {
            WtMessageHandler.showError(t);
          }
        }
      });
      add(removeImageItem);
      
      JMenuItem removeAllImagesItem = new JMenuItem(messages.getString("aiDialogImgRemoveAllButton"));
      removeAllImagesItem.addActionListener(new ActionListener() {
        @Override
        public void actionPerformed(ActionEvent e) {
          try {
            removeAllImages();
            setButtonState(true);
          } catch (Throwable t) {
            WtMessageHandler.showError(t);
          }
        }
      });
      add(removeAllImagesItem);
    }
    
  }

}
