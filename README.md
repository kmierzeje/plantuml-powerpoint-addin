# plantuml-powerpoint-addin

This add-in allows to embed PlantUML diagrams in PowerPoint presentations.

**Windows only. Mac is not supported.**

## Usage

The add-in adds `PlantUML` group to `Insert Tab` with `Diagram` button inside:

![Insert Diagram](./images/PlantUML-diagram-button.png)

1. Click the button to insert a new Diagram. A window will popup:

   ![Edit Dialog](./images/PlantUML-edit-dialog.png)

2. Edit your diagram.

   - Edit the diagram source in-place and see result on-the-fly.
   - Select predefined theme or browse for local theme file.
   - Change autofit mode to adapt diagram scale to shape size or shape size to diagram scale.
   - Import or export diagram source.

3. By default your input is sent to <https://www.plantuml.com> for rendering. If you want to use different server, type the address in the `PlantUML Server` box. The Add-in can also autostart local `plantuml.jar` server to render your diagrams, just locate the jar file using `Browse for 'plantuml.jar'` option.

   ![PlantUML server](./images/PlantUML-server-box.png)

   If this option fails due to security policy, run `java -jar plantuml.jar -picoweb` yourself and put `http://127.0.0.1:8080` in the box.

4. Close the window after finished editing.
5. If you want to update your diagram, open the context menu and select `Edit PlantUML`:

   ![Edit Menu](./images/PlantUML-edit-menu.png)

6. The diagram editor window will popup again.

## Download

[PlantUML PowerPoint Add-in 1.6](https://github.com/kmierzeje/plantuml-powerpoint-addin/releases/download/v1.6/PlantUml.ppam)

## Install

1. Open PowerPoint.
2. Go to Developer tab and select `PowerPoint Add-ins`.

   ![Add-ins ribbon](./images/PowerPoint-add-ins-ribbon.png)

3. In the popup window select `Add New...` and find `PlantUml.ppam`.

   ![Add-ins dialog](./images/PowerPoint-add-ins-dialog.png)

4. In the Security Notice that will popup, select `Enable Macros`.

   ![Add-ins security notice](./images/PowerPoint-add-ins-security-notice.png)

## Development and Building

### Prerequisites

- [VBA Sync Tool](https://github.com/chelh/VBASync)
- [Zip](http://infozip.sourceforge.net/Zip.html)

### Building

Run `build.bat path/to/target/PlantUml.ppam` in `src` directory.

### Development

1. Run `build.bat path/to/target/PlantUml.pptm` in `src` directory.
2. Open `path/to/target/PlantUml.pptm` with PowerPoint.
3. Now you can use `View Code` button on `Developer` tab to develop the add-in code.
4. In VBA Editor use `File/Export File...` menu to save updated files in `src/vba`. You can also run `VBA Sync Tool` GUI to export your changes.
5. Don't forget to issue a Pull Request.
