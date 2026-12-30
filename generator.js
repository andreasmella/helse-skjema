// generator.js - client-side DOCX generator (browser)
// Requires docx UMD (window.docx) and optionally FileSaver.js (saveAs).
(function() {
const config =
    window.HSO_CONFIG || {};
    // DOM refs
    const jsonFile = document.getElementById('jsonFile');
    const logoFile = document.getElementById('logoFile');
    const generateBtn = document.getElementById('generateBtn');
    const logEl = document.getElementById('log');
    const logoPreview = document.getElementById('logoPreview');
    const languageSelect = document.getElementById('languageSelect');
	const ageGroupSelect =
    document.getElementById('ageGroup');

const genderGroupSelect =
    document.getElementById('genderGroup');
    console.log("VERSION 204");

    function writeLog(msg) {
        if (logEl) logEl.textContent = msg;
        console.log('[helse-skjema] ' + msg);
    }

    function readFileAsText(file) {
        return new Promise((resolve, reject) => {
            const r = new FileReader();
            r.onload = () => resolve(r.result);
            r.onerror = () => reject(r.error);
            r.readAsText(file);
        });
    }

    function readFileAsDataURL(file) {
        return new Promise((resolve, reject) => {
            const r = new FileReader();
            r.onload = () => resolve(r.result);
            r.onerror = () => reject(r.error);
            r.readAsDataURL(file);
        });
    }

    function dataURLToUint8Array(dataURL) {
        // convert base64 dataURL to Uint8Array
        const idx = dataURL.indexOf(',');
        const base64 = idx >= 0 ? dataURL.slice(idx + 1) : dataURL;
        const binary_string = atob(base64);
        const len = binary_string.length;
        const bytes = new Uint8Array(len);
        for (let i = 0; i < len; i++) {
            bytes[i] = binary_string.charCodeAt(i);
        }
        return bytes;
    }

    function heuristicLongFieldNames() {
        return ['forespørsel', 'forespørsel om', 'begrunnelse', 'merknad', 'kommentar', 'tilleggsopplysninger', 'opplysninger', 'grunn', 'beskrivelse', 'journal', 'utredning', 'vilkår', 'saksopplysninger'];
    }

    function fieldIsLong(key, explicitList) {
        if (!key) return false;
        const k = key.toString().toLowerCase();
        if (explicitList && explicitList.length) {
            for (const e of explicitList) {
                if (e && k.includes(e.trim().toLowerCase())) return true;
            }
        }
        for (const h of heuristicLongFieldNames())
            if (k.includes(h)) return true;
        return false;
    }

    // --- START: FHIR Questionnaire renderer ---
    function renderFHIRQuestionnaire(q, Paragraph, TextRun, HeadingLevel, Table, TableRow, TableCell, WidthType, AlignmentType) {
        console.log("FHIR renderer kjører");
        console.log(q);
        console.log("Items:", q.item);
const language = q.language || "nb-NO";

const labels = {
 
"nb-NO": {
page: "Side",
of: "av",
signature: "Underskrift",
placeDate: "Sted og dato",
personInfo: "Personopplysninger",
name: "Navn",
nationalId: "Fødselsnummer (11 siffer)",
mobilePhone: "Mobiltelefon",
alternatePhone: "Alternativ telefon",
conditional: "Fylles kun ut dersom du svarer JA på:"
},
 
"nn-NO": {
page: "Side",
of: "av",
signature: "Underskrift",
placeDate: "Stad og dato",
personInfo: "Personopplysningar",
name: "Namn",
nationalId: "Fødselsnummer (11 siffer)",
mobilePhone: "Mobiltelefon",
alternatePhone: "Alternativt telefonnummer",
conditional: "Fyllast berre ut dersom du svarar JA på:"
},
 
"en-GB": {
page: "Page",
of: "of",
signature: "Signature",
placeDate: "Place and date",
personInfo: "Personal Information",
name: "Name",
nationalId: "National ID Number",
mobilePhone: "Mobile Phone",
alternatePhone: "Alternative phone number",
conditional: "Only applicable if you answered YES to:"
}
 
};
console.log("LANGUAGE:", language);
console.log("LABELS:", labels[language]);

const L =
    labels[language] ||
    labels[language?.substring(0,2)] ||
    labels["nb-NO"];
        const paragraphs = [];
        const personFields = [
            "Navn",
            "Fødselsnummer (11 siffer)",
            "Mobiltelefonnummer"
        ];

        function addPersonTable() {

    const fields = [
    L.name,
    L.nationalId,
    L.mobilePhone,
    L.alternatePhone
];

    for (const field of fields) {

        paragraphs.push(

            new Paragraph({

                spacing: {
                    before: 120,
                    after: 220
                },

                children: [

                    new TextRun({

                        text: field,

                        bold: true

                    })

                ]

            })

        );

        paragraphs.push(

            new Paragraph({

                spacing: {
                    after: 200
                },

                children: [

                    new TextRun(

                        "____________________________________________________________"

                    )

                ]

            })

        );

    }

}


        function isSimpleDataGroup(group) {

            if (!group.item)
                return false;

            const fields = group.item.filter(
                x =>
                x.type === "string" ||
                x.type === "date" ||
                x.type === "integer"
            );

            return (
                fields.length >= 2 &&
                fields.length <= 6
            );

        }

        function renderSimpleGroupTable(group) {

            const fields = group.item.filter(
                x =>
                x.type === "string" ||
                x.type === "date" ||
                x.type === "integer"
            );

            const rows = [];

            for (let i = 0; i < fields.length; i += 2) {

                const left = fields[i];
                const right = fields[i + 1];

                rows.push(

                    new TableRow({

                        children: [

                            new TableCell({
                                children: [
                                    new Paragraph(
                                        left?.text || ""
                                    )
                                ]
                            }),

                            new TableCell({
                                children: [
                                    new Paragraph(
                                        right?.text || ""
                                    )
                                ]
                            })

                        ]

                    })

                );

                rows.push(

                    new TableRow({

                        children: [

                            new TableCell({
                                children: [
                                    new Paragraph(
                                        "________________"
                                    )
                                ]
                            }),

                            new TableCell({
                                children: [
                                    new Paragraph(
                                        "________________"
                                    )
                                ]
                            })

                        ]

                    })

                );

            }

            paragraphs.push(

                new Table({

                    width: {
                        size: 100,
                        type: WidthType.PERCENTAGE
                    },
borders: {

    top: {
        style: "none",
        size: 0,
        color: "FFFFFF"
    },

    bottom: {
        style: "none",
        size: 0,
        color: "FFFFFF"
    },

    left: {
        style: "none",
        size: 0,
        color: "FFFFFF"
    },

    right: {
        style: "none",
        size: 0,
        color: "FFFFFF"
    },

    insideHorizontal: {
        style: "none",
        size: 0,
        color: "FFFFFF"
    },

    insideVertical: {
        style: "none",
        size: 0,
        color: "FFFFFF"
    }

},
                    rows

                })

            );

        }


function pushQuestion(text, level = 0, isBold = false) {
    if (!text) return;

    paragraphs.push(
        new Paragraph({
            spacing: {
                before: 140,
                after: 100
            },
            children: [
                new TextRun({
                    text: text,
                    bold: isBold,
                    size: 24
                })
            ]
        })
    );
}
        function pushSection(title) {
    paragraphs.push(
        new Paragraph({
            spacing: {
                before: 400,
                after: 200
            },
            children: [
                new TextRun({
                    text: title.toUpperCase(),
                    bold: true,
                    color: "006E8A",
                    size: 28
                })
            ]
        })
    );

    }

        function pushSubSection(title) {

    paragraphs.push(

        new Paragraph({

            spacing: {
                before: 400,
                after: 250
            },

            children: [

                new TextRun({

                    text: title.toUpperCase(),

                    bold: true,

                    color: "4A4A4A",

                    size: 24

                })

            ]

        })

    );

}

        function addShortField() {

            paragraphs.push(
    new Paragraph({

        spacing: {
            after: 340
        },

        children: [

            new TextRun(
                "____________________________________________________________"
            )

        ]

    })
);}
function getConditionalPrefix(it) {

    if (!it.enableWhen || it.enableWhen.length !== 1) {
        return "";
    }

    const rule = it.enableWhen[0];

    if (rule.operator !== "=") {
        return "";
    }

    // Ja/Nei basert på boolean
    if (rule.answerBoolean === true) {
        return "Hvis ja: ";
    }

    // Ja/Nei basert på answerCoding
    if (rule.answerCoding) {

        const code = String(
            rule.answerCoding.code || ""
        ).toLowerCase();

        const system = String(
            rule.answerCoding.system || ""
        );

        // Standard Ja/Nei-kodesett
        if (
            code === "1" &&
            system.includes("1101")
        ) {
            return "Hvis ja: ";
        }

        // Andre kodesett med eksplisitt "ja"
        if (code === "ja") {
            return "Hvis ja: ";
        }
    }

    return "";
}
function addInlineField(text) {

    paragraphs.push(
        new Paragraph({
            spacing: {
                before: 100,
                after: 160
            },
            children: [
                new TextRun({
                    text: /[?:]$/.test(text.trim())
    ? text.trim() + " "
    : text.trim() + ": ",
                    font: "Arial",
                    size: 24
                }),
                new TextRun({
                    text: "________________________",
                    font: "Arial",
                    size: 24
                })
            ]
        })
    );
}

        function addLongField() {

    paragraphs.push(
        new Table({
            width: {
                size: 100,
                type: WidthType.PERCENTAGE
            },
            rows: [
                new TableRow({
                    height: {
                        value: 2500
                    },
                    children: [
                        new TableCell({
                            children: [
                                new Paragraph("")
                            ]
                        })
                    ]
                })
            ]
        })
    );

}

        function renderOptions(answerOptions) {

    if (!Array.isArray(answerOptions))
        return;

    const labels = [];

    for (const opt of answerOptions) {

        let label = null;

        if (opt.valueString)
            label = opt.valueString;

        else if (
            opt.valueCoding &&
            opt.valueCoding.display
        )
            label = opt.valueCoding.display;

        if (!label)
            continue;

        labels.push(label);

    }

    const numericScale =

        labels.length >= 3 &&
        labels.every(x => !isNaN(Number(x)));

    if (numericScale) {

    const runs = [];

    labels.forEach((x, index) => {

        runs.push(

            new TextRun({

                text: "☐ ",

                font: "Segoe UI Symbol",

                size: 24

            })

        );

        runs.push(

            new TextRun({

                text: x,

                font: "Arial",

                size: 24

            })

        );

        if (index < labels.length - 1) {

            runs.push(

                new TextRun({

                    text: "      "

                })

            );

        }

    });

    paragraphs.push(

        new Paragraph({

            spacing: {
                after: 220
            },

            children: runs

        })

    );

    return;

}

if (
    labels.length <= 3
) {

    const runs = [];

labels.forEach((x, index) => {

    runs.push(
        new TextRun({
            text: "☐ ",
            font: "Segoe UI Symbol",
            size: 24
        })
    );

    runs.push(
        new TextRun({
            text: x,
            font: "Arial",
            size: 24
        })
    );

    if (index < labels.length - 1) {

        runs.push(
            new TextRun({
                text: "        "
            })
        );

    }

});

paragraphs.push(
    new Paragraph({

        spacing: {
            after: 120
        },

        children: runs

    })
);

}
else {
for (
    let i = 0;
    i < labels.length;
    i += 2
) {

    const left =
        labels[i] || "";

    const right =
        labels[i + 1] || "";

paragraphs.push(

    new Table({

        width: {
            size: 100,
            type: WidthType.PERCENTAGE
        },

        borders: {

            top: {
                style: "none",
                size: 0,
                color: "FFFFFF"
            },

            bottom: {
                style: "none",
                size: 0,
                color: "FFFFFF"
            },

            left: {
                style: "none",
                size: 0,
                color: "FFFFFF"
            },

            right: {
                style: "none",
                size: 0,
                color: "FFFFFF"
            },

            insideHorizontal: {
                style: "none",
                size: 0,
                color: "FFFFFF"
            },

            insideVertical: {
                style: "none",
                size: 0,
                color: "FFFFFF"
            }

        },

        rows: [

            new TableRow({

    height: {
        value: 350
    },

    children: [

                    new TableCell({

                        children: [

                            new Paragraph({

    children: [

        new TextRun({

    text: "☐ ",

    font: "Segoe UI Symbol",

    size: 24

}),
new TextRun({

    text: left,

    font: "Arial",

    size: 24

})

    ]

})

                        ]

                    }),

                    new TableCell({

                        children: [

                            new Paragraph({

    children: [

        ...(right ? [

    new TextRun({

        text: "☐ ",

        font: "Segoe UI Symbol",

        size: 24

    }),

    new TextRun({

        text: right,

        font: "Arial",

        size: 24

    })

] : [])


    ]

})

                        ]

                    })

                ]

            })

        ]

    })

);

}


}

}



function pushText(text) {

    if (text === null || text === undefined)
        return;

    const parts =
        String(text).split(/\r?\n/);

    for (const p of parts) {

        paragraphs.push(

            new Paragraph({

                spacing: {
                    after: 100
                },

                children: [

                    new TextRun({

                        text: String(p),

                        size: 24

                    })

                ]

            })

        );

    }

}

function getEnableWhenText(it, questionMap) {

    if (!it.enableWhen || !it.enableWhen.length)
        return null;

    const rule = it.enableWhen[0];

    const parentQuestion =
        questionMap[rule.question];

    if (!parentQuestion)
        return null;

    const ignoredQuestions = [
        "Alder",
        "Navn",
        "Høyde",
        "Vekt",
        "Kroppsmasseindeks"
    ];

    if (
        ignoredQuestions.includes(
            parentQuestion
        )
    ) {
        return null;
    }

    return (
L.conditional +
" " +
parentQuestion
);

}

        function getDependencyLevel(it) {

            if (
                !it.enableWhen ||
                !it.enableWhen.length
            ) {
                return 0;
            }

            return 1;

        }


        const questionMap = {};
        const dependencyMap = {};

function shouldRenderByAge(it) {

    if (!it.enableWhen) {
        return true;
    }

    const selectedAgeGroup =
        ageGroupSelect?.value || "all";
		if (
    selectedAgeGroup === "all"
) {
    return true;
}

    for (const rule of it.enableWhen) {

        if (
    rule.answerInteger === 16 &&
    rule.operator === "<"
) {
    return selectedAgeGroup === "child";
}

        if (
    rule.answerInteger === 16 &&
    rule.operator === ">="
) {
    return selectedAgeGroup === "adult";
}

    }

    return true;
}

function shouldRenderByGender(it) {

    if (!it.enableWhen) {
        return true;
    }

    const selectedGender =
        genderGroupSelect?.value || "all";
		
	console.log(
    "SELECTED GENDER:",
    genderGroupSelect?.value
);

		if (
    selectedGender === "all"
) {
    return true;
}

    for (const rule of it.enableWhen) {
		console.log(
    "GENDER CHECK",
    it.text,
    rule
);

        if (
            selectedGender === "male" &&
            rule.answerString === "Kvinne"
        ) {
            return false;
        }

        if (
            selectedGender === "female" &&
            rule.answerString === "Mann"
        ) {
            return false;
        }

    }

    return true;
}

        function walkItems(items, level = 0) {
            if (!Array.isArray(items)) return;
            for (const it of items) {

    if (!shouldRenderByAge(it)) {
        continue;
    }

    if (!shouldRenderByGender(it)) {
        continue;
    }

    console.log("ITEM", it.linkId, it.type, it.text);

const text = it.text || "";

if (
    text &&
    text.toLowerCase().includes("symptom")
) {
    console.log("SYMPTOM TREFF:", it);
}
if (
    text &&
    text.toLowerCase().includes(
        "symptomsett kronisk syke"
    )
) {
    continue;
}
                if (it.linkId && text) {

                    questionMap[it.linkId] = text;

                    if (
                        it.enableWhen &&
                        it.enableWhen.length
                    ) {

                        const parentId =
                            it.enableWhen[0].question;

                        if (!dependencyMap[parentId]) {
                            dependencyMap[parentId] = [];
                        }

                        dependencyMap[parentId].push(
                            it.linkId
                        );

                    }

                }

                /*const conditionalText =
                    getEnableWhenText(
                        it,
                        questionMap
                    );

                if (false && conditionalText) {

                    paragraphs.push(
                        new Paragraph({

                            spacing: {
                                before: 40,
                                after: 20
                            },

                            

                            children: [

                                new TextRun({

    text:
    conditionalText,

    italics: true,

    color: "666666",

    size: 18

})

                            ]

                        })
                    );

                }*/


                if (
                    text &&
                    text.includes("(Skjult)")
                ) {
                    continue;
                }
                if (
    text &&
    (
        text.toLowerCase().includes("query") ||
        text.toLowerCase().includes("reshid") ||
        text.toLowerCase().includes("symptomsett")
    )
) {
    continue;
}
                if (it.type === "group") {

                    const hiddenGroups = [
    "MOTTAKER",
    "INNSENDING",
    "OPPSUMMERING AV HELSERELATERTE SPØRSMÅL",
    "PERSONOPPLYSNINGER",
    "OPPSUMMERING"
    
];

                    if (
                        hiddenGroups.includes(
                            text.toUpperCase()
                        )
                    ) {

                        continue;

                    }
                    /*if (
                        isSimpleDataGroup(it)
                    ) {

                        if (level === 0)
                            pushSection(text);
                        else
                            pushSubSection(text);

                        renderSimpleGroupTable(it);

                        continue;
                    }*/

                    if (level === 0) {

                        pushSection(text);

                    } else {

                        pushSubSection(text);

                    }
					const conditionalText =
    getEnableWhenText(
        it,
        questionMap
    );

if (conditionalText) {

    paragraphs.push(

        new Paragraph({

            spacing: {
                before: 10,
                after: 80
            },

            children: [

                new TextRun({

                    text:
conditionalText,

                    italics: true,
bold: false,
color: "777777",
size: 20

                })

            ]

        })

    );

}

                    if (it.item)
                        walkItems(it.item, level + 1);

                } else if (it.type === 'display') {

    if (
        text &&
        (
            text.toLowerCase().includes("send inn") ||
            text.toLowerCase().includes("lagret i din journal") ||
            text.toLowerCase().includes("lagret i din journal")
        )
    ) {
console.log("FILTERT BORT", text);
        continue;
    }

    pushText(text);

    if (it.item)
        walkItems(it.item, level + 1);
} else {
                    const hiddenPersonFields = [

                        "Navn",

                        "Fødselsnummer (11 siffer)",

                        "Mobiltelefonnummer",

                        "Eventuelt annet telefonnummer vi kan nå deg på"

                    ];

                    if (
                        hiddenPersonFields.includes(text)
                    ) {
                        continue;
                    }

                    if (
    it.type === "string" ||
    it.type === "integer" ||
    it.type === "date" ||
    it.type === "quantity"
) {
    if (!text || !text.trim()) {
        continue;
    }

   if (it.enableWhen && it.enableWhen.length > 0) {

    const prefix = getConditionalPrefix(it);

    addInlineField(prefix + text);

} else {

        pushQuestion(
            text,
            getDependencyLevel(it)
        );

        addShortField();
    }

    continue;
}

                    const skipTextGroups = [

                        "HOVEDPÅRØRENDE",

                        "PÅRØRENDE",

                        "BARN I FAMILIEN"

                    ];

                    if (
                        skipTextGroups.includes(
                            text.toUpperCase()
                        )
                    ) {

                        continue;

                    }
                    if (
                        it.type === "text" &&
                        !it.item &&
                        text.length > 0
                    ) {

                        pushQuestion(text);

                        addLongField();

                        continue;
                    }
					if (it.type === "boolean") {

    paragraphs.push(
        new Paragraph({
            spacing: {
                before: 100,
                after: 100
            },
            children: [
                new TextRun({
                    text: "☐ ",
                    font: "Segoe UI Symbol",
                    size: 24
                }),
                new TextRun({
                    text: text,
                    font: "Arial",
                    size: 24
                })
            ]
        })
    );

if (it.item) {

    const children = it.item;

    for (const child of children) {

        if (
            child.type === "choice" &&
            child.text &&
            text &&
            child.text.toLowerCase().trim() ===
                text.toLowerCase().trim()
        ) {

            const originalText = child.text;

            child.text = "";

            walkItems([child], level + 1);

            child.text = originalText;

        } else {

            walkItems([child], level + 1);

        }
    }
}

continue;
}
                    pushQuestion(
    text,
    level,
    true
);

if (it.answerOption) {

    renderOptions(
        it.answerOption
    );

}
else if (
    it.answerValueSet &&
    q.contained
) {

    const valueSetId =
        it.answerValueSet.replace(
            "#",
            ""
        );

    const valueSet =
        q.contained.find(
            c =>
                c.resourceType ===
                    "ValueSet" &&
                c.id === valueSetId
        );

    if (
        valueSet &&
        valueSet.compose &&
        valueSet.compose.include &&
        valueSet.compose.include.length &&
        valueSet.compose.include[0].concept
    ) {

        const fakeOptions =
            valueSet.compose
                .include[0]
                .concept
                .map(
                    c => ({
                        valueCoding: {
                            display:
                                c.display
                        }
                    })
                );

        renderOptions(
            fakeOptions
        );

    }

}

if (
    it.initial &&
    it.initial.length
) {
                        for (const init of it.initial) {
                            const v = init.valueString || init.valueBoolean || (init.valueCoding && init.valueCoding.display) || init.valueDate || init.valueInteger;
                            if (v !== undefined) paragraphs.push(new Paragraph({
                                children: [new TextRun(String('  (Default: ' + v + ')'))]
                            }));
                        }
                    }
                    if (it.item) walkItems(it.item, level + 1);
                }
            }
        }

        if (q.title) {
    paragraphs.push(
        new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: {
                after: 350
            },
            children: [
                new TextRun({
                    text: q.title.toUpperCase(),
                    bold: true,
                    size: 36
                })
            ]
        })
    );
}

        paragraphs.push(
            new Paragraph({
                text: ""
            })
        );

        pushSubSection(
    L.personInfo
);

        addPersonTable();
	console.log(
    "QUESTIONNAIRE DESCRIPTION:",
    q.description
);

if (
    q.description &&
    !q.description.toLowerCase().includes(
        "symptomsett"
    )
) {
    paragraphs.push(
        new Paragraph({
            alignment: AlignmentType.CENTER,
            spacing: {
                after: 400
            },
            children: [
                new TextRun({
                    text: q.description,
                    italics: true,
                    color: "666666",
                    size: 22
                })
            ]
        })
    );
}
        walkItems(
            q.item || q.items || [],
            0
        );

        paragraphs.push(
            new Paragraph({
                text: ""
            })
        );

        paragraphs.push(
    new Paragraph({
        spacing: {
            before: 400,
after: 180
        },
        children: [
            new TextRun({
                text: L.placeDate + ":",
                bold: true,
                size: 24
            })
        ]
    })
);

paragraphs.push(
    new Paragraph({
        spacing: {
            after: 250
        },
        children: [
            new TextRun(
                "________________________________________________________________________________"
            )
        ]
    })
);

paragraphs.push(
    new Paragraph({
        spacing: {
            before: 200,
after: 180
        },
        children: [
            new TextRun({
                text: L.signature + ":",
                bold: true,
                size: 24
            })
        ]
    })
);

paragraphs.push(
    new Paragraph({
        spacing: {
            after: 400
        },
        children: [
            new TextRun(
                "________________________________________________________________________________"
            )
        ]
    })
);

        return paragraphs;
    }
    // --- END: FHIR renderer ---

    async function buildDocxFromJson(jsonObj, logoDataURL, longFieldNames) {
        if (!window.docx) throw new Error('docx library (window.docx) ikke funnet. Sjekk at du har lastet scriptet via CDN.');
        const {
    Document,
    Packer,
    Paragraph,
    TextRun,
    HeadingLevel,
    ImageRun,
    Footer,
    Header,
    AlignmentType,
    Table,
    TableRow,
    TableCell,
    WidthType,
    PageNumber
} = window.docx;

        const doc = new Document({

    styles: {

        default: {

            document: {

                run: {

                    font: "Arial"

                }

            }

        }

    },

    sections: []

});

        // Header with logo if provided (robust handling)
        let headerChildren = [];
        if (logoDataURL) {
            try {
                // convert to binary for ImageRun
                const bytes = dataURLToUint8Array(logoDataURL);
                headerChildren.push(
    new Paragraph({

        alignment: AlignmentType.RIGHT,

        children: [

            new ImageRun({

                data: bytes,

                transformation: {
                    width: 180,
                    height: 36
                }

            })

        ]

    })
);
            } catch (e) {
                console.warn('[helse-skjema] Kunne ikke bruke logo, hopper over. Error:', e);
            }
        }

        // create a Header instance if we have header children
        const headerObj = headerChildren.length ? new Header({
            children: headerChildren
        }) : undefined;
		
		const firstPageHeaderObj =
    headerChildren.length
        ? new Header({
              children: headerChildren
          })
        : undefined;

        // Footer - simple text
const selectedLanguage =
    languageSelect?.value || "nb-NO";
const footerLabels = {

    "nb-NO": {
        page: "Side",
        of: "av"
    },

    "nn-NO": {
        page: "Side",
        of: "av"
    },

    "en-GB": {
        page: "Page",
        of: "of"
    }

};

const FL =
    footerLabels[selectedLanguage] ||
    footerLabels["nb-NO"];	
		
const footer = new Footer({

    children: [

        new Paragraph({

            alignment: AlignmentType.RIGHT,

            children: [

                new TextRun({

                    children: [

                        FL.page + " ",

PageNumber.CURRENT,

" " + FL.of + " ",

PageNumber.TOTAL_PAGES

                    ]

                })

            ]

        })

    ]

});

        const children = [];

        // If JSON looks like a FHIR Questionnaire, render nicely
        //if (jsonObj && (jsonObj.resourceType === 'Questionnaire' || jsonObj.resourceType === 'QuestionnaireResponse')) {


let questionnaire =
    jsonObj?.resourceType === "Questionnaire"
        ? jsonObj
        : jsonObj?.entry?.find(
            e =>
                e.resource?.resourceType === "Questionnaire" &&
                e.resource?.language === selectedLanguage
        )?.resource;

if (!questionnaire) {
    questionnaire =
        jsonObj?.entry?.find(
            e => e.resource?.resourceType === "Questionnaire"
        )?.resource;
}
if (
    questionnaire &&
    languageSelect &&
    languageSelect.value
) {
    questionnaire.language =
        languageSelect.value;
}


        if (questionnaire) {

            const fhirChildren =
                renderFHIRQuestionnaire(
                    questionnaire,
                    Paragraph,
                    TextRun,
                    HeadingLevel,
                    Table,
                    TableRow,
                    TableCell,
                    WidthType,
                    AlignmentType
                );

            for (const p of fhirChildren) {
                children.push(p);
            }

        } else {
            // default heading
            children.push(new Paragraph({
                text: jsonObj && jsonObj.title ? jsonObj.title : 'Skjema om helseopplysninger',
                heading: HeadingLevel.HEADING_1
            }));

            const shortFields = ['navn', 'fornavn', 'etternavn', 'adresse', 'postnummer', 'poststed', 'telefon', 'epost', 'fodselsnummer', 'fødselsdato', 'kommunenummer'];

            if (jsonObj) {
                const patientLike = jsonObj.patient || jsonObj.pasient || jsonObj.person || jsonObj.personalia || jsonObj.personopplysninger || {};
                let anyShort = false;
                for (const sf of shortFields) {
                    if (patientLike && (patientLike[sf] || patientLike[sf.toLowerCase()])) {
                        const v = patientLike[sf] || patientLike[sf.toLowerCase()];
                        children.push(new Paragraph({
                            children: [new TextRun({
                                text: sf + ': ',
                                bold: true
                            }), new TextRun(String(v))]
                        }));
                        anyShort = true;
                    }
                }
                for (const sf of shortFields) {
                    if (jsonObj[sf]) {
                        children.push(new Paragraph({
                            children: [new TextRun({
                                text: sf + ': ',
                                bold: true
                            }), new TextRun(String(jsonObj[sf]))]
                        }));
                        anyShort = true;
                    }
                }
                if (anyShort) children.push(new Paragraph({
                    text: '',
                    spacing: {
                        after: 200
                    }
                }));

                function pushField(key, value) {
                    if (value === null || value === undefined) return;
                    if (typeof value === 'object') {
                        try {
                            value = JSON.stringify(value, null, 2);
                        } catch (e) {
                            value = String(value);
                        }
                    }
                    const isLong = fieldIsLong(key, longFieldNames);
                    children.push(new Paragraph({
                        children: [new TextRun({
                            text: prettifyKey(key) + ':',
                            bold: true
                        })]
                    }));
                    if (isLong) {
                        const parts = String(value).split(/\r?\n/);
                        if (parts.length === 0) parts.push(String(value));
                        for (const p of parts) {
                            children.push(new Paragraph({
                                children: [new TextRun(String(p))]
                            }));
                        }
                    } else {
                        children.push(new Paragraph({
                            children: [new TextRun(String(value))]
                        }));
                    }
                    children.push(new Paragraph({
                        text: ''
                    }));
                }

                if (Array.isArray(jsonObj.fields) && jsonObj.fields.length) {
                    for (const f of jsonObj.fields) {
                        if (f && typeof f === 'object') {
                            const key = f.name || f.id || f.key || 'felt';
                            const val = f.value !== undefined ? f.value : (f.default || '');
                            pushField(key, val);
                        }
                    }
                } else {
                    const topKeys = Object.keys(jsonObj).filter(k => !['title', 'patient', 'pasient', 'person', 'personalia', 'fields'].includes(k));
                    topKeys.sort();
                    for (const k of topKeys) pushField(k, jsonObj[k]);
                }
            }
        }

const section = {

    properties: {
        titlePage: true
    },

    headers: firstPageHeaderObj
        ? {
              first: firstPageHeaderObj
          }
        : {},

    footers: {
        first: footer,
        default: footer
    },

    children
};

        doc.addSection(section);
        return Packer.toBlob(doc);
    }

    function prettifyKey(k) {
        if (!k) return '';
        const spaced = k.replace(/([a-z])([A-Z])/g, '$1 $2').replace(/[_\-]+/g, ' ');
        return spaced.charAt(0).toUpperCase() + spaced.slice(1);
    }

    generateBtn.addEventListener('click', async () => {
        try {
            writeLog('Starter generering...');
            if (!jsonFile.files || jsonFile.files.length === 0) return writeLog('Velg en JSON-fil først.');

            // library checks
            if (!window.docx) {
                writeLog('Feil: docx-bibliotek ikke funnet. Sjekk at script tag for docx er med i index.html.');
                return;
            }

            // read JSON
            writeLog('Laster JSON-fil...');
            const txt = await readFileAsText(jsonFile.files[0]);
            let jsonObj;
            try {
                jsonObj = JSON.parse(txt);
if (
    jsonObj &&
    languageSelect &&
    languageSelect.value
) {
    jsonObj.language =
        languageSelect.value;
}
let selectedLanguage =
    languageSelect?.value || "auto";
            } catch (e) {
                return writeLog('JSON-feil: ' + e.message);
            }

            // optional logo
            let logoDataURL = null;
            if (logoFile.files && logoFile.files.length > 0) {
                writeLog('Laster logo...');
                try {
                    logoDataURL = await readFileAsDataURL(logoFile.files[0]);
                    if (logoPreview) logoPreview.innerHTML = '<img src="' + logoDataURL + '" alt="logo" style="max-height:40px;">';
                } catch (e) {
                    writeLog('Kunne ikke lese logo-fil: ' + (e && e.message));
                    logoDataURL = null;
                }
            }
            writeLog('Bygger DOCX — vent litt...');

            const blob = await buildDocxFromJson(jsonObj, logoDataURL);
            const filename = (jsonObj && jsonObj.filename) ? jsonObj.filename.replace(/\.[^.]+$/, '') + '.docx' : 'helse-skjema.docx';

            // Try FileSaver.saveAs, fallback to anchor download
            if (typeof saveAs === 'function') {
                saveAs(blob, filename);
            } else {
                // fallback
                const url = URL.createObjectURL(blob);
                const a = document.createElement('a');
                a.href = url;
                a.download = filename;
                document.body.appendChild(a);
                a.click();
                setTimeout(() => {
                    URL.revokeObjectURL(url);
                    a.remove();
                }, 5000);
            }
            writeLog('Ferdig — fil forsøkes lastet ned: ' + filename + '. Hvis ingenting skjer, se konsoll (F12).');
        } catch (err) {
            console.error(err);
            writeLog('Feil under generering: ' + (err && err.message ? err.message : String(err)));
        }
    });
})();


