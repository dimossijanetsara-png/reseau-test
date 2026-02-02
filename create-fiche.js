const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, ImageRun,
        AlignmentType, WidthType, ShadingType, BorderStyle, HeadingLevel } = require('docx');
const fs = require('fs');

const border = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
const borders = { top: border, bottom: border, left: border, right: border };

// Charger le logo
const logoImage = fs.readFileSync('totalenergies_logo.png');

const doc = new Document({
  styles: {
    default: { 
      document: { 
        run: { font: "Arial", size: 22 } 
      } 
    },
    paragraphStyles: [
      { 
        id: "Heading1", 
        name: "Heading 1", 
        basedOn: "Normal", 
        next: "Normal", 
        quickFormat: true,
        run: { size: 32, bold: true, font: "Arial", color: "EE3124" },
        paragraph: { spacing: { before: 240, after: 180 }, outlineLevel: 0 } 
      },
      { 
        id: "Heading2", 
        name: "Heading 2", 
        basedOn: "Normal", 
        next: "Normal", 
        quickFormat: true,
        run: { size: 26, bold: true, font: "Arial", color: "333333" },
        paragraph: { spacing: { before: 180, after: 120 }, outlineLevel: 1 } 
      },
    ]
  },
  sections: [{
    properties: {
      page: {
        size: {
          width: 12240,
          height: 15840
        },
        margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
      }
    },
    children: [
      // Logo TotalEnergies
      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 360 },
        children: [
          new ImageRun({
            type: "png",
            data: logoImage,
            transformation: { width: 300, height: 100 },
            altText: { title: "Logo TotalEnergies", description: "Logo officiel de TotalEnergies", name: "TotalEnergies" }
          })
        ]
      }),

      new Paragraph({
        alignment: AlignmentType.CENTER,
        spacing: { after: 480 },
        children: [
          new TextRun({
            text: "Fiche d'Information Société",
            font: "Arial",
            size: 28,
            bold: true,
            color: "666666"
          })
        ]
      }),

      // Informations générales
      new Paragraph({
        heading: HeadingLevel.HEADING_1,
        children: [new TextRun("Informations Générales")]
      }),

      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        columnWidths: [3500, 5860],
        rows: [
          new TableRow({
            children: [
              new TableCell({
                borders,
                width: { size: 3500, type: WidthType.DXA },
                shading: { fill: "F2F2F2", type: ShadingType.CLEAR },
                margins: { top: 100, bottom: 100, left: 150, right: 150 },
                children: [new Paragraph({ children: [new TextRun({ text: "Raison sociale", bold: true })] })]
              }),
              new TableCell({
                borders,
                width: { size: 5860, type: WidthType.DXA },
                margins: { top: 100, bottom: 100, left: 150, right: 150 },
                children: [new Paragraph({ children: [new TextRun("TotalEnergies SE")] })]
              })
            ]
          }),
          new TableRow({
            children: [
              new TableCell({
                borders,
                width: { size: 3500, type: WidthType.DXA },
                shading: { fill: "F2F2F2", type: ShadingType.CLEAR },
                margins: { top: 100, bottom: 100, left: 150, right: 150 },
                children: [new Paragraph({ children: [new TextRun({ text: "Forme juridique", bold: true })] })]
              }),
              new TableCell({
                borders,
                width: { size: 5860, type: WidthType.DXA },
                margins: { top: 100, bottom: 100, left: 150, right: 150 },
                children: [new Paragraph({ children: [new TextRun("Société Européenne (SE)")] })]
              })
            ]
          }),
          new TableRow({
            children: [
              new TableCell({
                borders,
                width: { size: 3500, type: WidthType.DXA },
                shading: { fill: "F2F2F2", type: ShadingType.CLEAR },
                margins: { top: 100, bottom: 100, left: 150, right: 150 },
                children: [new Paragraph({ children: [new TextRun({ text: "Siège social", bold: true })] })]
              }),
              new TableCell({
                borders,
                width: { size: 5860, type: WidthType.DXA },
                margins: { top: 100, bottom: 100, left: 150, right: 150 },
                children: [new Paragraph({ children: [new TextRun("2 Place Jean Millier - La Défense 6, 92400 Courbevoie, France")] })]
              })
            ]
          }),
          new TableRow({
            children: [
              new TableCell({
                borders,
                width: { size: 3500, type: WidthType.DXA },
                shading: { fill: "F2F2F2", type: ShadingType.CLEAR },
                margins: { top: 100, bottom: 100, left: 150, right: 150 },
                children: [new Paragraph({ children: [new TextRun({ text: "SIREN", bold: true })] })]
              }),
              new TableCell({
                borders,
                width: { size: 5860, type: WidthType.DXA },
                margins: { top: 100, bottom: 100, left: 150, right: 150 },
                children: [new Paragraph({ children: [new TextRun("542 051 180")] })]
              })
            ]
          }),
          new TableRow({
            children: [
              new TableCell({
                borders,
                width: { size: 3500, type: WidthType.DXA },
                shading: { fill: "F2F2F2", type: ShadingType.CLEAR },
                margins: { top: 100, bottom: 100, left: 150, right: 150 },
                children: [new Paragraph({ children: [new TextRun({ text: "RCS", bold: true })] })]
              }),
              new TableCell({
                borders,
                width: { size: 5860, type: WidthType.DXA },
                margins: { top: 100, bottom: 100, left: 150, right: 150 },
                children: [new Paragraph({ children: [new TextRun("Nanterre")] })]
              })
            ]
          }),
          new TableRow({
            children: [
              new TableCell({
                borders,
                width: { size: 3500, type: WidthType.DXA },
                shading: { fill: "F2F2F2", type: ShadingType.CLEAR },
                margins: { top: 100, bottom: 100, left: 150, right: 150 },
                children: [new Paragraph({ children: [new TextRun({ text: "Secteur d'activité", bold: true })] })]
              }),
              new TableCell({
                borders,
                width: { size: 5860, type: WidthType.DXA },
                margins: { top: 100, bottom: 100, left: 150, right: 150 },
                children: [new Paragraph({ children: [new TextRun("Énergie multi-énergies")] })]
              })
            ]
          })
        ]
      }),

      new Paragraph({ text: "", spacing: { after: 240 } }),

      // Présentation
      new Paragraph({
        heading: HeadingLevel.HEADING_1,
        children: [new TextRun("Présentation de l'Entreprise")]
      }),

      new Paragraph({
        spacing: { after: 180 },
        children: [
          new TextRun("TotalEnergies est une compagnie multi-énergies mondiale intégrée de production et de fourniture d'énergies. Le groupe opère dans tous les segments de la chaîne pétrolière et gazière, de l'exploration à la distribution, tout en développant ses activités dans les énergies renouvelables et l'électricité.")
        ]
      }),

      new Paragraph({
        spacing: { after: 180 },
        children: [
          new TextRun("Créée en 1924 sous le nom de Compagnie Française des Pétroles (CFP), l'entreprise a évolué au fil des fusions et acquisitions pour devenir l'un des leaders mondiaux de l'énergie. En mai 2021, le groupe a changé son nom de Total en TotalEnergies pour refléter son engagement dans la transition énergétique et son positionnement multi-énergies.")
        ]
      }),

      new Paragraph({ text: "", spacing: { after: 240 } }),

      // Chiffres clés
      new Paragraph({
        heading: HeadingLevel.HEADING_1,
        children: [new TextRun("Chiffres Clés")]
      }),

      new Table({
        width: { size: 100, type: WidthType.PERCENTAGE },
        columnWidths: [4680, 4680],
        rows: [
          new TableRow({
            children: [
              new TableCell({
                borders,
                width: { size: 4680, type: WidthType.DXA },
                shading: { fill: "FEE5E5", type: ShadingType.CLEAR },
                margins: { top: 100, bottom: 100, left: 150, right: 150 },
                children: [new Paragraph({ 
                  alignment: AlignmentType.CENTER,
                  children: [new TextRun({ text: "Employés", bold: true, size: 24 })] 
                })]
              }),
              new TableCell({
                borders,
                width: { size: 4680, type: WidthType.DXA },
                shading: { fill: "FEE5E5", type: ShadingType.CLEAR },
                margins: { top: 100, bottom: 100, left: 150, right: 150 },
                children: [new Paragraph({ 
                  alignment: AlignmentType.CENTER,
                  children: [new TextRun({ text: "Présence mondiale", bold: true, size: 24 })] 
                })]
              })
            ]
          }),
          new TableRow({
            children: [
              new TableCell({
                borders,
                width: { size: 4680, type: WidthType.DXA },
                margins: { top: 100, bottom: 100, left: 150, right: 150 },
                children: [new Paragraph({ 
                  alignment: AlignmentType.CENTER,
                  children: [new TextRun({ text: "Plus de 100 000", size: 28, bold: true, color: "EE3124" })] 
                })]
              }),
              new TableCell({
                borders,
                width: { size: 4680, type: WidthType.DXA },
                margins: { top: 100, bottom: 100, left: 150, right: 150 },
                children: [new Paragraph({ 
                  alignment: AlignmentType.CENTER,
                  children: [new TextRun({ text: "130 pays", size: 28, bold: true, color: "EE3124" })] 
                })]
              })
            ]
          }),
          new TableRow({
            children: [
              new TableCell({
                borders,
                width: { size: 4680, type: WidthType.DXA },
                shading: { fill: "FEE5E5", type: ShadingType.CLEAR },
                margins: { top: 100, bottom: 100, left: 150, right: 150 },
                children: [new Paragraph({ 
                  alignment: AlignmentType.CENTER,
                  children: [new TextRun({ text: "Stations-service", bold: true, size: 24 })] 
                })]
              }),
              new TableCell({
                borders,
                width: { size: 4680, type: WidthType.DXA },
                shading: { fill: "FEE5E5", type: ShadingType.CLEAR },
                margins: { top: 100, bottom: 100, left: 150, right: 150 },
                children: [new Paragraph({ 
                  alignment: AlignmentType.CENTER,
                  children: [new TextRun({ text: "Nationalités", bold: true, size: 24 })] 
                })]
              })
            ]
          }),
          new TableRow({
            children: [
              new TableCell({
                borders,
                width: { size: 4680, type: WidthType.DXA },
                margins: { top: 100, bottom: 100, left: 150, right: 150 },
                children: [new Paragraph({ 
                  alignment: AlignmentType.CENTER,
                  children: [new TextRun({ text: "Plus de 16 400", size: 28, bold: true, color: "EE3124" })] 
                })]
              }),
              new TableCell({
                borders,
                width: { size: 4680, type: WidthType.DXA },
                margins: { top: 100, bottom: 100, left: 150, right: 150 },
                children: [new Paragraph({ 
                  alignment: AlignmentType.CENTER,
                  children: [new TextRun({ text: "Plus de 150", size: 28, bold: true, color: "EE3124" })] 
                })]
              })
            ]
          })
        ]
      }),

      new Paragraph({ text: "", spacing: { after: 240 } }),

      // Domaines d'activité
      new Paragraph({
        heading: HeadingLevel.HEADING_1,
        children: [new TextRun("Domaines d'Activité")]
      }),

      new Paragraph({
        heading: HeadingLevel.HEADING_2,
        children: [new TextRun("Exploration & Production")]
      }),

      new Paragraph({
        spacing: { after: 180 },
        children: [
          new TextRun("Exploration, développement et production de pétrole, de gaz naturel et de GNL à travers le monde.")
        ]
      }),

      new Paragraph({
        heading: HeadingLevel.HEADING_2,
        children: [new TextRun("Raffinage & Chimie")]
      }),

      new Paragraph({
        spacing: { after: 180 },
        children: [
          new TextRun("Activités de raffinage, pétrochimie, chimie de spécialités et production de biocarburants. Le pôle emploie plus de 50 000 personnes.")
        ]
      }),

      new Paragraph({
        heading: HeadingLevel.HEADING_2,
        children: [new TextRun("Énergies Renouvelables & Électricité")]
      }),

      new Paragraph({
        spacing: { after: 180 },
        children: [
          new TextRun("Production et fourniture d'électricité à partir de sources renouvelables (solaire, éolien terrestre et offshore), ainsi que développement de solutions de stockage par batteries, d'hydrogène vert et de biogaz.")
        ]
      }),

      new Paragraph({
        heading: HeadingLevel.HEADING_2,
        children: [new TextRun("Marketing & Services")]
      }),

      new Paragraph({
        spacing: { after: 180 },
        children: [
          new TextRun("Réseau mondial de distribution avec plus de 16 400 stations-service, principalement en Europe et en Afrique.")
        ]
      }),

      new Paragraph({ text: "", spacing: { after: 240 } }),

      // Innovation & Recherche
      new Paragraph({
        heading: HeadingLevel.HEADING_1,
        children: [new TextRun("Innovation & Recherche")]
      }),

      new Paragraph({
        spacing: { after: 180 },
        children: [
          new TextRun("TotalEnergies dispose de 18 centres de recherche internes où travaillent 4 900 ingénieurs et techniciens. Le groupe collabore avec des institutions académiques prestigieuses comme le Collège de France et l'ESPCI ParisTech pour développer des solutions innovantes dans les domaines de l'énergie, du carbone et de l'environnement.")
        ]
      }),

      new Paragraph({ text: "", spacing: { after: 240 } }),

      // Engagement pour la transition énergétique
      new Paragraph({
        heading: HeadingLevel.HEADING_1,
        children: [new TextRun("Engagement pour la Transition Énergétique")]
      }),

      new Paragraph({
        spacing: { after: 180 },
        children: [
          new TextRun("TotalEnergies s'est engagé dans une transformation profonde vers la neutralité carbone d'ici 2050, en développant massivement les énergies renouvelables, l'hydrogène bas carbone, et les solutions de décarbonation. Le changement de nom en 2021 illustre cette ambition multi-énergies et l'engagement du groupe dans la transition énergétique mondiale.")
        ]
      }),

      new Paragraph({ text: "", spacing: { after: 360 } }),

      // Pied de page
      new Paragraph({
        alignment: AlignmentType.CENTER,
        border: {
          top: { style: BorderStyle.SINGLE, size: 6, color: "EE3124" }
        },
        spacing: { before: 240 },
        children: [
          new TextRun({
            text: "www.totalenergies.com",
            font: "Arial",
            size: 20,
            color: "666666",
            italics: true
          })
        ]
      })
    ]
  }]
});

Packer.toBuffer(doc).then(buffer => {
  fs.writeFileSync("Fiche_TotalEnergies.docx", buffer);
  console.log("Document créé avec succès avec le vrai logo !");
});