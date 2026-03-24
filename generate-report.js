const express = require('express');
const { Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, 
        AlignmentType, BorderStyle, WidthType, ShadingType, HeadingLevel, PageBreak } = require('docx');
const fs = require('fs');
const path = require('path');

const app = express();
app.use(express.json());
app.use(express.static(__dirname));

// Scoring functions
function calculateLayerScores(data) {
    // Layer 1: Stability (Questions 1-7)
    // Reverse scoring for negative items (1, 4)
    const stability = {
        q1: 6 - data.q1, // Reverse (high stress awareness is bad)
        q2: data.q2,     // Regulation ability
        q3: data.q3,     // Emotional awareness
        q4: 6 - data.q4, // Reverse (defensiveness)
        q5: data.q5,     // Self-compassion
        q6: data.q6,     // Recovery
        q7: data.q7      // Relational connection
    };
    const stabilityScore = Object.values(stability).reduce((a, b) => a + b, 0);
    const stabilityPercent = (stabilityScore / 35) * 100;

    // Layer 2: Clarity (Questions 8-15)
    // Reverse scoring for negative items (8, 10, 13, 15)
    const clarity = {
        q8: 6 - data.q8,   // Reverse (working memory struggle)
        q9: data.q9,       // External tools use
        q10: 6 - data.q10, // Reverse (impulsivity)
        q11: data.q11,     // Deliberate decisions
        q12: data.q12,     // Task breakdown
        q13: 6 - data.q13, // Reverse (catastrophizing)
        q14: data.q14,     // Cognitive flexibility
        q15: 6 - data.q15  // Reverse (intermediate belief)
    };
    const clarityScore = Object.values(clarity).reduce((a, b) => a + b, 0);
    const clarityPercent = (clarityScore / 40) * 100;

    // Layer 3: Agency (Questions 16-22)
    // Reverse scoring for negative item (17)
    const agency = {
        q16: data.q16,     // Autonomy
        q17: 6 - data.q17, // Reverse (forced motivation)
        q18: data.q18,     // Competence
        q19: data.q19,     // Competence under strain
        q20: data.q20,     // Relatedness
        q21: data.q21,     // Repair efforts
        q22: data.q22      // Values connection
    };
    const agencyScore = Object.values(agency).reduce((a, b) => a + b, 0);
    const agencyPercent = (agencyScore / 35) * 100;

    // Overall capacity
    const overallScore = stabilityScore + clarityScore + agencyScore;
    const overallPercent = (overallScore / 110) * 100;

    return {
        stability: { score: stabilityScore, percent: stabilityPercent, max: 35 },
        clarity: { score: clarityScore, percent: clarityPercent, max: 40 },
        agency: { score: agencyScore, percent: agencyPercent, max: 35 },
        overall: { score: overallScore, percent: overallPercent, max: 110 }
    };
}

function getCapacityLevel(percent) {
    if (percent >= 80) return { level: 'High Capacity', color: '4CAF50', status: 'STRONG' };
    if (percent >= 60) return { level: 'Moderate Capacity', color: 'FFC107', status: 'FUNCTIONAL' };
    if (percent >= 40) return { level: 'Reduced Capacity', color: 'FF9800', status: 'STRAINED' };
    return { level: 'Significantly Impaired', color: 'F44336', status: 'CRITICAL' };
}

function generateRecommendations(scores, data) {
    const recommendations = {
        stability: [],
        clarity: [],
        agency: [],
        immediate: []
    };

    // Stability recommendations
    if (scores.stability.percent < 70) {
        if (data.q1 >= 4) {
            recommendations.stability.push({
                priority: 'HIGH',
                title: 'Threat System Activation Management',
                description: 'Your physical stress responses are frequently activated. This indicates chronic threat system dominance.',
                action: 'Practice the S.H.I.F.T. protocol: Start with 5-7-5 breathing (5 seconds in, 7 seconds out) for 2 minutes when you notice stress signals. This activates the vagal brake and shifts you from threat to soothe system.'
            });
            recommendations.immediate.push('Begin daily breathing practice (5 min morning, 5 min evening)');
        }
        if (data.q2 <= 2) {
            recommendations.stability.push({
                priority: 'HIGH',
                title: 'Soothe System Activation Skills',
                description: 'You currently lack accessible techniques to calm yourself under pressure.',
                action: 'Build your Soothe Menu: (1) Compassionate hand (hand on heart with warmth), (2) Safe place imagery, (3) Supportive self-talk phrase. Practice these daily when NOT stressed so they\'re available when needed.'
            });
        }
        if (data.q5 <= 2) {
            recommendations.stability.push({
                priority: 'MEDIUM',
                title: 'Self-Compassion Development',
                description: 'You tend to be self-critical rather than self-compassionate during difficulties.',
                action: 'When facing challenges, use this phrase: "This is a moment of difficulty. Difficulty is part of being human. May I be kind to myself." This activates soothe system via oxytocin release.'
            });
        }
        if (data.q6 <= 2) {
            recommendations.stability.push({
                priority: 'MEDIUM',
                title: 'Recovery Practices',
                description: 'You\'re not taking adequate time to recover between stressful periods.',
                action: 'Schedule 10-minute "soothe breaks" between high-demand activities. Even brief recovery prevents chronic threat system activation.'
            });
            recommendations.immediate.push('Block 10-minute recovery periods in calendar after meetings');
        }
    }

    // Clarity recommendations
    if (scores.clarity.percent < 70) {
        if (data.q8 >= 4) {
            recommendations.clarity.push({
                priority: 'HIGH',
                title: 'Working Memory Protection',
                description: 'Your working memory is significantly impaired under stress (capacity drops from 7 items to 2-3).',
                action: 'Use External Working Memory: Write everything down immediately. Brain is for thinking, not storage. Use notebook or digital capture tool before trying to hold information mentally.'
            });
            recommendations.immediate.push('Get a dedicated capture notebook/app - use it exclusively for working memory offload');
        }
        if (data.q9 <= 2) {
            recommendations.clarity.push({
                priority: 'HIGH',
                title: 'Implement External Cognitive Support',
                description: 'You\'re not using external tools to manage cognitive load.',
                action: 'Set up a simple capture system: (1) Running task list, (2) Decision log, (3) Calendar blocking. Reference these instead of holding in mind.'
            });
        }
        if (data.q10 >= 4) {
            recommendations.clarity.push({
                priority: 'HIGH',
                title: 'Inhibition Restoration',
                description: 'Your impulse control is compromised under pressure, leading to reactive rather than deliberate actions.',
                action: 'Implement the 5-Second Rule: Before responding to high-stakes emails, messages, or requests, count to 5 and take one breath. This re-engages prefrontal cortex.'
            });
            recommendations.immediate.push('Add "Wait 5 seconds" sticky note to monitor as reminder');
        }
        if (data.q13 >= 4) {
            recommendations.clarity.push({
                priority: 'HIGH',
                title: 'Cognitive Restructuring - Catastrophizing',
                description: 'You frequently engage in catastrophic thinking, which consumes working memory and amplifies threat.',
                action: 'When you notice "disaster" thoughts, use Beck\'s 3-step process: (1) Label it: "That\'s catastrophizing", (2) Evidence check: "What\'s actually happening?", (3) Balanced thought: State the facts without extreme language.'
            });
        }
        if (data.q15 >= 4) {
            recommendations.clarity.push({
                priority: 'MEDIUM',
                title: 'Intermediate Belief Challenge',
                description: 'You hold the belief that mistakes equal incompetence. This belief activates under stress and distorts thinking.',
                action: 'Challenge this belief: "Do I think other competent people are perfect? No. So competence includes making and correcting errors. I\'m applying a double standard to myself."'
            });
        }
        if (data.q12 <= 2) {
            recommendations.clarity.push({
                priority: 'MEDIUM',
                title: 'Planning Under Load',
                description: 'You struggle to break complex tasks into steps when overwhelmed.',
                action: 'Use One-Step Sequencing: When stuck, identify ONLY the next single action. Complete it before planning further. This matches your reduced working memory capacity under strain.'
            });
        }
    }

    // Agency recommendations
    if (scores.agency.percent < 70) {
        if (data.q16 <= 2 || data.q17 >= 4) {
            recommendations.agency.push({
                priority: 'HIGH',
                title: 'Autonomy Restoration',
                description: 'You perceive most work as forced rather than chosen, which suppresses prefrontal cortex function.',
                action: 'Choice Audit: Even within constraints, identify your choices. Example: "I choose to do this project because it serves my values/career/team." Reframing obligation as choice reactivates agency.'
            });
            recommendations.immediate.push('List 3 choices you actually have in current work situation');
        }
        if (data.q18 <= 2 || data.q19 <= 2) {
            recommendations.agency.push({
                priority: 'HIGH',
                title: 'Competence Recognition',
                description: 'You struggle to recognize your own effectiveness, especially under pressure.',
                action: 'Daily Competence Inventory: Each evening, write 2-3 things you did effectively today, even small things. This reactivates reward circuitry and counters error-detection bias.'
            });
            recommendations.immediate.push('Start competence journal - 2 minutes each evening');
        }
        if (data.q20 <= 2) {
            recommendations.agency.push({
                priority: 'MEDIUM',
                title: 'Relatedness Building',
                description: 'You feel disconnected from colleagues, which depletes agency.',
                action: 'Micro-Connection Practice: One 2-minute genuine conversation per day. Quality over quantity. This activates oxytocin and soothe system.'
            });
        }
        if (data.q21 <= 2) {
            recommendations.agency.push({
                priority: 'MEDIUM',
                title: 'Relational Repair Protocol',
                description: 'You avoid repairing strained relationships, which compounds isolation.',
                action: 'Use 4-step repair: (1) Acknowledge: "I was harsh/absent", (2) Context: "I was overwhelmed", (3) Impact: "That probably felt...", (4) Reconnect: "That\'s not who I want to be with you"'
            });
        }
        if (data.q22 <= 2) {
            recommendations.agency.push({
                priority: 'MEDIUM',
                title: 'Values Connection',
                description: 'Your work feels disconnected from what matters to you.',
                action: 'Values-Action Linking: Identify 2-3 core values. Then find how current work, even if difficult, serves those values. This requires full PFC function, so do this when calm, not during tunnel.'
            });
        }
    }

    return recommendations;
}

function createReportDocument(data, scores, recommendations) {
    const capacityLevels = {
        overall: getCapacityLevel(scores.overall.percent),
        stability: getCapacityLevel(scores.stability.percent),
        clarity: getCapacityLevel(scores.clarity.percent),
        agency: getCapacityLevel(scores.agency.percent)
    };

    const border = { style: BorderStyle.SINGLE, size: 1, color: "CCCCCC" };
    const borders = { top: border, bottom: border, left: border, right: border };

    const doc = new Document({
        styles: {
            default: {
                document: {
                    run: { font: "Poppins", size: 24 }
                }
            },
            paragraphStyles: [
                {
                    id: "Heading1",
                    name: "Heading 1",
                    basedOn: "Normal",
                    next: "Normal",
                    quickFormat: true,
                    run: { size: 32, bold: true, font: "Poppins", color: "1B2A4A" },
                    paragraph: { spacing: { before: 480, after: 240 }, outlineLevel: 0 }
                },
                {
                    id: "Heading2",
                    name: "Heading 2",
                    basedOn: "Normal",
                    next: "Normal",
                    quickFormat: true,
                    run: { size: 28, bold: true, font: "Poppins", color: "2D3748" },
                    paragraph: { spacing: { before: 360, after: 180 }, outlineLevel: 1 }
                },
                {
                    id: "Heading3",
                    name: "Heading 3",
                    basedOn: "Normal",
                    next: "Normal",
                    quickFormat: true,
                    run: { size: 26, bold: true, font: "Poppins", color: "3A7A9B" },
                    paragraph: { spacing: { before: 240, after: 120 }, outlineLevel: 2 }
                }
            ]
        },
        sections: [{
            properties: {
                page: {
                    size: { width: 12240, height: 15840 },
                    margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 }
                }
            },
            children: [
                // Title Page
                new Paragraph({
                    children: [
                        new TextRun({
                            text: "THE EXECUTIVE FRAME™",
                            size: 48,
                            bold: true,
                            color: "1B2A4A"
                        })
                    ],
                    alignment: AlignmentType.CENTER,
                    spacing: { after: 240 }
                }),
                new Paragraph({
                    children: [
                        new TextRun({
                            text: "INDIVIDUAL CAPACITY ASSESSMENT REPORT",
                            size: 32,
                            color: "3A7A9B"
                        })
                    ],
                    alignment: AlignmentType.CENTER,
                    spacing: { after: 480 }
                }),
                
                // Participant Info Table
                new Table({
                    width: { size: 9360, type: WidthType.DXA },
                    columnWidths: [3000, 6360],
                    rows: [
                        new TableRow({
                            children: [
                                new TableCell({
                                    borders,
                                    width: { size: 3000, type: WidthType.DXA },
                                    shading: { fill: "EDF2F7", type: ShadingType.CLEAR },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun({ text: "Participant Name", bold: true })] })]
                                }),
                                new TableCell({
                                    borders,
                                    width: { size: 6360, type: WidthType.DXA },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun(data.participantName)] })]
                                })
                            ]
                        }),
                        new TableRow({
                            children: [
                                new TableCell({
                                    borders,
                                    width: { size: 3000, type: WidthType.DXA },
                                    shading: { fill: "EDF2F7", type: ShadingType.CLEAR },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun({ text: "Role/Position", bold: true })] })]
                                }),
                                new TableCell({
                                    borders,
                                    width: { size: 6360, type: WidthType.DXA },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun(data.role || "N/A")] })]
                                })
                            ]
                        }),
                        new TableRow({
                            children: [
                                new TableCell({
                                    borders,
                                    width: { size: 3000, type: WidthType.DXA },
                                    shading: { fill: "EDF2F7", type: ShadingType.CLEAR },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun({ text: "Organization", bold: true })] })]
                                }),
                                new TableCell({
                                    borders,
                                    width: { size: 6360, type: WidthType.DXA },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun(data.organization || "N/A")] })]
                                })
                            ]
                        }),
                        new TableRow({
                            children: [
                                new TableCell({
                                    borders,
                                    width: { size: 3000, type: WidthType.DXA },
                                    shading: { fill: "EDF2F7", type: ShadingType.CLEAR },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun({ text: "Department/Practice", bold: true })] })]
                                }),
                                new TableCell({
                                    borders,
                                    width: { size: 6360, type: WidthType.DXA },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun(data.department || "N/A")] })]
                                })
                            ]
                        }),
                        new TableRow({
                            children: [
                                new TableCell({
                                    borders,
                                    width: { size: 3000, type: WidthType.DXA },
                                    shading: { fill: "EDF2F7", type: ShadingType.CLEAR },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun({ text: "Assessment Date", bold: true })] })]
                                }),
                                new TableCell({
                                    borders,
                                    width: { size: 6360, type: WidthType.DXA },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun(data.assessmentDate)] })]
                                })
                            ]
                        }),
                        new TableRow({
                            children: [
                                new TableCell({
                                    borders,
                                    width: { size: 3000, type: WidthType.DXA },
                                    shading: { fill: "EDF2F7", type: ShadingType.CLEAR },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun({ text: "Organization", bold: true })] })]
                                }),
                                new TableCell({
                                    borders,
                                    width: { size: 6360, type: WidthType.DXA },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun("Professional Services")] })]
                                })
                            ]
                        })
                    ]
                }),

                new Paragraph({ text: "", spacing: { after: 480 } }),

                // Executive Summary
                new Paragraph({
                    heading: HeadingLevel.HEADING_1,
                    children: [new TextRun("EXECUTIVE SUMMARY")]
                }),

                new Paragraph({
                    children: [
                        new TextRun({
                            text: "Overall Capacity Status: ",
                            bold: true
                        }),
                        new TextRun({
                            text: capacityLevels.overall.level,
                            bold: true,
                            color: capacityLevels.overall.color
                        }),
                        new TextRun({
                            text: ` (${Math.round(scores.overall.percent)}%)`
                        })
                    ],
                    spacing: { after: 240 }
                }),

                new Paragraph({
                    children: [
                        new TextRun("This assessment measures your performance capacity across three neurobiologically-validated layers: Stability (emotional regulation and threat-soothe system balance), Clarity (executive function and cognitive patterns), and Agency (autonomy, competence, and relatedness). These layers are interdependent—when one is compromised, the others deteriorate predictably.")
                    ],
                    spacing: { after: 360 }
                }),

                // Scores Table
                new Paragraph({
                    heading: HeadingLevel.HEADING_2,
                    children: [new TextRun("CAPACITY SCORES BY LAYER")]
                }),

                new Table({
                    width: { size: 9360, type: WidthType.DXA },
                    columnWidths: [2800, 1800, 2560, 2200],
                    rows: [
                        new TableRow({
                            children: [
                                new TableCell({
                                    borders,
                                    width: { size: 2800, type: WidthType.DXA },
                                    shading: { fill: "1B2A4A", type: ShadingType.CLEAR },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun({ text: "Layer", bold: true, color: "FFFFFF" })] })]
                                }),
                                new TableCell({
                                    borders,
                                    width: { size: 1800, type: WidthType.DXA },
                                    shading: { fill: "1B2A4A", type: ShadingType.CLEAR },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun({ text: "Score", bold: true, color: "FFFFFF" })], alignment: AlignmentType.CENTER })]
                                }),
                                new TableCell({
                                    borders,
                                    width: { size: 2560, type: WidthType.DXA },
                                    shading: { fill: "1B2A4A", type: ShadingType.CLEAR },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun({ text: "Percentage", bold: true, color: "FFFFFF" })], alignment: AlignmentType.CENTER })]
                                }),
                                new TableCell({
                                    borders,
                                    width: { size: 2200, type: WidthType.DXA },
                                    shading: { fill: "1B2A4A", type: ShadingType.CLEAR },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun({ text: "Status", bold: true, color: "FFFFFF" })], alignment: AlignmentType.CENTER })]
                                })
                            ]
                        }),
                        // Stability row
                        new TableRow({
                            children: [
                                new TableCell({
                                    borders,
                                    width: { size: 2800, type: WidthType.DXA },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun({ text: "Layer 1: Stability (EI)", bold: true })] })]
                                }),
                                new TableCell({
                                    borders,
                                    width: { size: 1800, type: WidthType.DXA },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun(`${scores.stability.score}/${scores.stability.max}`)], alignment: AlignmentType.CENTER })]
                                }),
                                new TableCell({
                                    borders,
                                    width: { size: 2560, type: WidthType.DXA },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun(`${Math.round(scores.stability.percent)}%`)], alignment: AlignmentType.CENTER })]
                                }),
                                new TableCell({
                                    borders,
                                    width: { size: 2200, type: WidthType.DXA },
                                    shading: { fill: capacityLevels.stability.color, type: ShadingType.CLEAR },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun({ text: capacityLevels.stability.status, bold: true, color: "FFFFFF" })], alignment: AlignmentType.CENTER })]
                                })
                            ]
                        }),
                        // Clarity row
                        new TableRow({
                            children: [
                                new TableCell({
                                    borders,
                                    width: { size: 2800, type: WidthType.DXA },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun({ text: "Layer 2: Clarity (EF)", bold: true })] })]
                                }),
                                new TableCell({
                                    borders,
                                    width: { size: 1800, type: WidthType.DXA },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun(`${scores.clarity.score}/${scores.clarity.max}`)], alignment: AlignmentType.CENTER })]
                                }),
                                new TableCell({
                                    borders,
                                    width: { size: 2560, type: WidthType.DXA },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun(`${Math.round(scores.clarity.percent)}%`)], alignment: AlignmentType.CENTER })]
                                }),
                                new TableCell({
                                    borders,
                                    width: { size: 2200, type: WidthType.DXA },
                                    shading: { fill: capacityLevels.clarity.color, type: ShadingType.CLEAR },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun({ text: capacityLevels.clarity.status, bold: true, color: "FFFFFF" })], alignment: AlignmentType.CENTER })]
                                })
                            ]
                        }),
                        // Agency row
                        new TableRow({
                            children: [
                                new TableCell({
                                    borders,
                                    width: { size: 2800, type: WidthType.DXA },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun({ text: "Layer 3: Agency (SDT)", bold: true })] })]
                                }),
                                new TableCell({
                                    borders,
                                    width: { size: 1800, type: WidthType.DXA },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun(`${scores.agency.score}/${scores.agency.max}`)], alignment: AlignmentType.CENTER })]
                                }),
                                new TableCell({
                                    borders,
                                    width: { size: 2560, type: WidthType.DXA },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun(`${Math.round(scores.agency.percent)}%`)], alignment: AlignmentType.CENTER })]
                                }),
                                new TableCell({
                                    borders,
                                    width: { size: 2200, type: WidthType.DXA },
                                    shading: { fill: capacityLevels.agency.color, type: ShadingType.CLEAR },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun({ text: capacityLevels.agency.status, bold: true, color: "FFFFFF" })], alignment: AlignmentType.CENTER })]
                                })
                            ]
                        }),
                        // Overall row
                        new TableRow({
                            children: [
                                new TableCell({
                                    borders,
                                    width: { size: 2800, type: WidthType.DXA },
                                    shading: { fill: "F5F5F5", type: ShadingType.CLEAR },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun({ text: "OVERALL CAPACITY", bold: true })] })]
                                }),
                                new TableCell({
                                    borders,
                                    width: { size: 1800, type: WidthType.DXA },
                                    shading: { fill: "F5F5F5", type: ShadingType.CLEAR },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun({ text: `${scores.overall.score}/${scores.overall.max}`, bold: true })], alignment: AlignmentType.CENTER })]
                                }),
                                new TableCell({
                                    borders,
                                    width: { size: 2560, type: WidthType.DXA },
                                    shading: { fill: "F5F5F5", type: ShadingType.CLEAR },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun({ text: `${Math.round(scores.overall.percent)}%`, bold: true })], alignment: AlignmentType.CENTER })]
                                }),
                                new TableCell({
                                    borders,
                                    width: { size: 2200, type: WidthType.DXA },
                                    shading: { fill: capacityLevels.overall.color, type: ShadingType.CLEAR },
                                    margins: { top: 80, bottom: 80, left: 120, right: 120 },
                                    children: [new Paragraph({ children: [new TextRun({ text: capacityLevels.overall.status, bold: true, color: "FFFFFF" })], alignment: AlignmentType.CENTER })]
                                })
                            ]
                        })
                    ]
                }),

                new Paragraph({ text: "", spacing: { after: 360 } }),

                // Page break before detailed analysis
                new Paragraph({ children: [new PageBreak()] }),

                // DETAILED LAYER ANALYSIS - STABILITY
                new Paragraph({
                    heading: HeadingLevel.HEADING_1,
                    children: [new TextRun("LAYER 1: STABILITY ANALYSIS")]
                }),

                new Paragraph({
                    children: [
                        new TextRun({ text: "Score: ", bold: true }),
                        new TextRun(`${scores.stability.score}/${scores.stability.max} (${Math.round(scores.stability.percent)}%) - `),
                        new TextRun({ text: capacityLevels.stability.level, bold: true, color: capacityLevels.stability.color })
                    ],
                    spacing: { after: 240 }
                }),

                new Paragraph({
                    heading: HeadingLevel.HEADING_3,
                    children: [new TextRun("What This Layer Measures")]
                }),

                new Paragraph({
                    children: [new TextRun("Stability reflects your ability to regulate the Threat-Drive-Soothe system (Gilbert), manage emotional responses, and maintain physiological calm under pressure. This layer is foundational—when the threat system dominates, it suppresses prefrontal cortex function, making both Clarity and Agency impossible.")],
                    spacing: { after: 240 }
                }),

                new Paragraph({
                    heading: HeadingLevel.HEADING_3,
                    children: [new TextRun("Key Findings")]
                }),

                ...generateStabilityFindings(data, scores.stability.percent),

                // Recommendations for Stability
                ...(recommendations.stability.length > 0 ? [
                    new Paragraph({
                        heading: HeadingLevel.HEADING_2,
                        children: [new TextRun("STABILITY RECOMMENDATIONS")]
                    }),
                    ...generateRecommendationParagraphs(recommendations.stability)
                ] : []),

                new Paragraph({ text: "", spacing: { after: 240 } }),

                // Page break before Clarity section
                new Paragraph({ children: [new PageBreak()] }),

                // LAYER 2: CLARITY
                new Paragraph({
                    heading: HeadingLevel.HEADING_1,
                    children: [new TextRun("LAYER 2: CLARITY ANALYSIS")]
                }),

                new Paragraph({
                    children: [
                        new TextRun({ text: "Score: ", bold: true }),
                        new TextRun(`${scores.clarity.score}/${scores.clarity.max} (${Math.round(scores.clarity.percent)}%) - `),
                        new TextRun({ text: capacityLevels.clarity.level, bold: true, color: capacityLevels.clarity.color })
                    ],
                    spacing: { after: 240 }
                }),

                new Paragraph({
                    heading: HeadingLevel.HEADING_3,
                    children: [new TextRun("What This Layer Measures")]
                }),

                new Paragraph({
                    children: [new TextRun("Clarity assesses your executive function capacity (Barkley) and cognitive patterns (Beck). Under sustained pressure, working memory drops from 7 items to 2-3, inhibition fails, and automatic thoughts colonize limited cognitive resources. This layer determines decision quality and strategic thinking.")],
                    spacing: { after: 240 }
                }),

                new Paragraph({
                    heading: HeadingLevel.HEADING_3,
                    children: [new TextRun("Key Findings")]
                }),

                ...generateClarityFindings(data, scores.clarity.percent),

                // Recommendations for Clarity
                ...(recommendations.clarity.length > 0 ? [
                    new Paragraph({
                        heading: HeadingLevel.HEADING_2,
                        children: [new TextRun("CLARITY RECOMMENDATIONS")]
                    }),
                    ...generateRecommendationParagraphs(recommendations.clarity)
                ] : []),

                new Paragraph({ text: "", spacing: { after: 240 } }),

                // Page break before Agency section
                new Paragraph({ children: [new PageBreak()] }),

                // LAYER 3: AGENCY
                new Paragraph({
                    heading: HeadingLevel.HEADING_1,
                    children: [new TextRun("LAYER 3: AGENCY ANALYSIS")]
                }),

                new Paragraph({
                    children: [
                        new TextRun({ text: "Score: ", bold: true }),
                        new TextRun(`${scores.agency.score}/${scores.agency.max} (${Math.round(scores.agency.percent)}%) - `),
                        new TextRun({ text: capacityLevels.agency.level, bold: true, color: capacityLevels.agency.color })
                    ],
                    spacing: { after: 240 }
                }),

                new Paragraph({
                    heading: HeadingLevel.HEADING_3,
                    children: [new TextRun("What This Layer Measures")]
                }),

                new Paragraph({
                    children: [new TextRun("Agency measures your experience of autonomy, competence, and relatedness (Self-Determination Theory). When these psychological needs are met, intrinsic motivation emerges and performance becomes sustainable. When absent, controlled motivation or amotivation dominates, depleting prefrontal resources.")],
                    spacing: { after: 240 }
                }),

                new Paragraph({
                    heading: HeadingLevel.HEADING_3,
                    children: [new TextRun("Key Findings")]
                }),

                ...generateAgencyFindings(data, scores.agency.percent),

                // Recommendations for Agency
                ...(recommendations.agency.length > 0 ? [
                    new Paragraph({
                        heading: HeadingLevel.HEADING_2,
                        children: [new TextRun("AGENCY RECOMMENDATIONS")]
                    }),
                    ...generateRecommendationParagraphs(recommendations.agency)
                ] : []),

                // Page break before action plan
                new Paragraph({ children: [new PageBreak()] }),

                // IMMEDIATE ACTION PLAN
                new Paragraph({
                    heading: HeadingLevel.HEADING_1,
                    children: [new TextRun("30-DAY ACTION PLAN")]
                }),

                new Paragraph({
                    children: [new TextRun("Based on your assessment results, these are the highest-priority actions to restore capacity. Implement sequentially: Stability first, then Clarity, then Agency. Attempting to work on all layers simultaneously when capacity is reduced will fail.")],
                    spacing: { after: 360 }
                }),

                ...(recommendations.immediate.length > 0 ? [
                    new Paragraph({
                        heading: HeadingLevel.HEADING_2,
                        children: [new TextRun("Week 1: Immediate Interventions")]
                    }),
                    ...recommendations.immediate.map((action, idx) =>
                        new Paragraph({
                            children: [
                                new TextRun({ text: `${idx + 1}. `, bold: true }),
                                new TextRun(action)
                            ],
                            spacing: { after: 180 }
                        })
                    )
                ] : []),

                new Paragraph({
                    heading: HeadingLevel.HEADING_2,
                    children: [new TextRun("Week 2-4: Build Practices")]
                }),

                new Paragraph({
                    children: [new TextRun("Continue Week 1 actions while adding one new practice per week from your layer-specific recommendations above. Track what works. Adjust based on results, not theory.")],
                    spacing: { after: 240 }
                }),

                new Paragraph({
                    heading: HeadingLevel.HEADING_2,
                    children: [new TextRun("Progress Indicators")]
                }),

                new Paragraph({
                    children: [
                        new TextRun("You'll know interventions are working when you notice:\n", { bold: true }),
                        new TextRun("• Physical stress symptoms decrease in frequency or intensity\n"),
                        new TextRun("• You can hold more information in mind during complex tasks\n"),
                        new TextRun("• Automatic catastrophic thoughts occur less frequently\n"),
                        new TextRun("• You recognize choices where previously you saw only obligations\n"),
                        new TextRun("• Recovery feels possible, not just another task")
                    ],
                    spacing: { after: 360 }
                }),

                // Page break before resources
                new Paragraph({ children: [new PageBreak()] }),

                // APPENDIX
                new Paragraph({
                    heading: HeadingLevel.HEADING_1,
                    children: [new TextRun("APPENDIX: SCIENTIFIC FOUNDATIONS")]
                }),

                new Paragraph({
                    heading: HeadingLevel.HEADING_2,
                    children: [new TextRun("The S.H.I.F.T. Protocol")]
                }),

                new Paragraph({
                    children: [new TextRun("When you notice capacity deterioration, use this neurobiologically-informed sequence:")],
                    spacing: { after: 120 }
                }),

                new Paragraph({
                    children: [
                        new TextRun("S - Slow: ", { bold: true }),
                        new TextRun("Interrupt threat system. Extend exhale (5 in, 7 out) for 90 seconds.")
                    ],
                    spacing: { after: 120 }
                }),

                new Paragraph({
                    children: [
                        new TextRun("H - Hold: ", { bold: true }),
                        new TextRun("Activate soothe system. Hand on heart + compassionate self-talk: \"This is difficult. May I be kind to myself.\"")
                    ],
                    spacing: { after: 120 }
                }),

                new Paragraph({
                    children: [
                        new TextRun("I - Initiate: ", { bold: true }),
                        new TextRun("Restore working memory. Write everything down. Identify single next action only.")
                    ],
                    spacing: { after: 120 }
                }),

                new Paragraph({
                    children: [
                        new TextRun("F - Frame: ", { bold: true }),
                        new TextRun("Interrupt automatic thoughts. Label the distortion. Check evidence. State balanced thought.")
                    ],
                    spacing: { after: 120 }
                }),

                new Paragraph({
                    children: [
                        new TextRun("T - Time: ", { bold: true }),
                        new TextRun("Protect prefrontal function. Defer meaning-making until capacity returns.")
                    ],
                    spacing: { after: 120 }
                }),

                new Paragraph({
                    children: [
                        new TextRun("+ Plus: ", { bold: true }),
                        new TextRun("Integration phase (after capacity restored). Audit choices, name competencies, repair relationships, connect to values.")
                    ],
                    spacing: { after: 360 }
                }),

                new Paragraph({
                    heading: HeadingLevel.HEADING_2,
                    children: [new TextRun("Theoretical Foundations")]
                }),

                new Paragraph({
                    children: [
                        new TextRun("This assessment integrates five evidence-based frameworks:\n\n", { bold: true }),
                        new TextRun("1. Paul Gilbert's Threat-Drive-Soothe System: ", { bold: true }),
                        new TextRun("Explains why threat system dominance disables performance\n\n"),
                        new TextRun("2. Russell Barkley's Executive Function Model: ", { bold: true }),
                        new TextRun("Identifies specific cognitive capacities that collapse under load\n\n"),
                        new TextRun("3. Aaron Beck's Cognitive Model: ", { bold: true }),
                        new TextRun("Shows how automatic thoughts colonize working memory\n\n"),
                        new TextRun("4. Self-Determination Theory: ", { bold: true }),
                        new TextRun("Grounds motivation in autonomy, competence, relatedness\n\n"),
                        new TextRun("5. Neuroscience of Performance: ", { bold: true }),
                        new TextRun("Maps each layer to specific brain systems (amygdala, PFC, ACC, ventral striatum)")
                    ],
                    spacing: { after: 360 }
                }),

                new Paragraph({ text: "", spacing: { after: 240 } }),

                // Final note
                new Paragraph({
                    children: [
                        new TextRun({ text: "Next Steps\n\n", bold: true, size: 26 }),
                        new TextRun("Share this report with your manager or coach. The Executive Frame™ is most effective when integrated into your team's operating rhythms. Contact your your organization leadership for information about workshops, certification programs, or 1:1 coaching using this framework.")
                    ],
                    spacing: { after: 360 }
                }),

                new Paragraph({
                    children: [new TextRun("Report generated by The Executive Frame™ Assessment Tool | your organization")],
                    alignment: AlignmentType.CENTER,
                    spacing: { before: 480 }
                })
            ]
        }]
    });

    return doc;
}

function generateStabilityFindings(data, percent) {
    const findings = [];
    
    if (data.q1 >= 4) {
        findings.push(new Paragraph({
            children: [
                new TextRun({ text: "• Threat System Activation: ", bold: true }),
                new TextRun("You frequently experience physical stress symptoms (rapid heartbeat, shallow breathing, tension). This indicates chronic sympathetic nervous system arousal, which suppresses prefrontal cortex function and makes strategic thinking impossible.")
            ],
            spacing: { after: 180 }
        }));
    }
    
    if (data.q2 <= 2) {
        findings.push(new Paragraph({
            children: [
                new TextRun({ text: "• Soothe Access Deficit: ", bold: true }),
                new TextRun("You currently lack effective self-regulation techniques. Without accessible soothe system activation practices, threat system dominance becomes chronic, creating a self-reinforcing cycle of dysregulation.")
            ],
            spacing: { after: 180 }
        }));
    }
    
    if (data.q4 >= 4) {
        findings.push(new Paragraph({
            children: [
                new TextRun({ text: "• Defensive Reactivity: ", bold: true }),
                new TextRun("When threatened, you become defensive or reactive. This is a predictable threat system response, but it damages relationships and reduces collaborative capacity.")
            ],
            spacing: { after: 180 }
        }));
    }
    
    if (data.q5 <= 2) {
        findings.push(new Paragraph({
            children: [
                new TextRun({ text: "• Self-Compassion Gap: ", bold: true }),
                new TextRun("You are self-critical rather than self-compassionate. Research shows self-compassion activates soothe system (oxytocin release), while self-criticism activates threat system. Your current pattern amplifies stress rather than regulating it.")
            ],
            spacing: { after: 180 }
        }));
    }
    
    if (percent >= 70) {
        findings.push(new Paragraph({
            children: [
                new TextRun({ text: "• Strong Foundation: ", bold: true, color: "4CAF50" }),
                new TextRun("Your stability layer is functional. You have accessible regulation techniques and can shift from threat to soothe system when needed. This provides the foundation for effective clarity and agency.")
            ],
            spacing: { after: 180 }
        }));
    }
    
    if (findings.length === 0) {
        findings.push(new Paragraph({
            children: [new TextRun("No significant concerns identified in stability measures.")],
            spacing: { after: 180 }
        }));
    }
    
    return findings;
}

function generateClarityFindings(data, percent) {
    const findings = [];
    
    if (data.q8 >= 4) {
        findings.push(new Paragraph({
            children: [
                new TextRun({ text: "• Working Memory Collapse: ", bold: true }),
                new TextRun("Under stress, your working memory capacity drops significantly (from ~7 items to 2-3). This is a predictable prefrontal cortex suppression response. Without external memory tools, you're trying to solve complex problems with drastically reduced cognitive capacity.")
            ],
            spacing: { after: 180 }
        }));
    }
    
    if (data.q10 >= 4) {
        findings.push(new Paragraph({
            children: [
                new TextRun({ text: "• Inhibition Failure: ", bold: true }),
                new TextRun("Your impulse control deteriorates under pressure, leading to reactive rather than deliberate actions. This reflects Barkley's model of executive dysfunction—the prefrontal brake system fails when threat is high.")
            ],
            spacing: { after: 180 }
        }));
    }
    
    if (data.q13 >= 4) {
        findings.push(new Paragraph({
            children: [
                new TextRun({ text: "• Catastrophic Thinking Pattern: ", bold: true }),
                new TextRun("You frequently catastrophize (\"this will be a disaster\"). These automatic thoughts consume your limited working memory, creating a feedback loop: reduced capacity → catastrophic thoughts → further capacity reduction. Beck's cognitive model explains this spiral.")
            ],
            spacing: { after: 180 }
        }));
    }
    
    if (data.q15 >= 4) {
        findings.push(new Paragraph({
            children: [
                new TextRun({ text: "• Intermediate Belief Activated: ", bold: true }),
                new TextRun("You hold the belief \"if I make a mistake, I'm incompetent.\" Under stress, this conditional belief activates and distorts your interpretation of events, amplifying threat and reducing objective assessment.")
            ],
            spacing: { after: 180 }
        }));
    }
    
    if (percent >= 70) {
        findings.push(new Paragraph({
            children: [
                new TextRun({ text: "• Functional Clarity: ", bold: true, color: "4CAF50" }),
                new TextRun("Your executive functions remain largely intact under pressure. You can hold multiple pieces of information, pause before reacting, and challenge unhelpful thoughts. This clarity enables effective problem-solving even during difficult periods.")
            ],
            spacing: { after: 180 }
        }));
    }
    
    if (findings.length === 0) {
        findings.push(new Paragraph({
            children: [new TextRun("No significant concerns identified in clarity measures.")],
            spacing: { after: 180 }
        }));
    }
    
    return findings;
}

function generateAgencyFindings(data, percent) {
    const findings = [];
    
    if (data.q16 <= 2 || data.q17 >= 4) {
        findings.push(new Paragraph({
            children: [
                new TextRun({ text: "• Autonomy Deficit: ", bold: true }),
                new TextRun("You experience your work as forced rather than chosen. Neuroscience shows this perception suppresses prefrontal cortex activity and activates threat-based compliance rather than engagement. Even small increases in perceived choice restore agency.")
            ],
            spacing: { after: 180 }
        }));
    }
    
    if (data.q18 <= 2 || data.q19 <= 2) {
        findings.push(new Paragraph({
            children: [
                new TextRun({ text: "• Competence Invisibility: ", bold: true }),
                new TextRun("You struggle to recognize your own effectiveness. Under strain, the anterior cingulate cortex (error detection system) becomes hyperactive, making mistakes salient while competence becomes invisible. This depletes motivation and agency.")
            ],
            spacing: { after: 180 }
        }));
    }
    
    if (data.q20 <= 2) {
        findings.push(new Paragraph({
            children: [
                new TextRun({ text: "• Relational Disconnection: ", bold: true }),
                new TextRun("You feel disconnected from colleagues. Relatedness is a basic psychological need—without it, work becomes transactional and agency collapses. Connection activates oxytocin and soothe system, restoring capacity.")
            ],
            spacing: { after: 180 }
        }));
    }
    
    if (data.q22 <= 2) {
        findings.push(new Paragraph({
            children: [
                new TextRun({ text: "• Values Disconnect: ", bold: true }),
                new TextRun("Your work feels disconnected from what matters to you. Without meaning, motivation becomes purely controlled (external pressure). This is neurobiologically unsustainable—prefrontal resources deplete rapidly under forced compliance.")
            ],
            spacing: { after: 180 }
        }));
    }
    
    if (percent >= 70) {
        findings.push(new Paragraph({
            children: [
                new TextRun({ text: "• Strong Agency: ", bold: true, color: "4CAF50" }),
                new TextRun("You experience genuine choice, recognize your competence, feel connected to others, and find meaning in your work. This combination produces intrinsic motivation—the most sustainable form of engagement. Your agency is intact even under pressure.")
            ],
            spacing: { after: 180 }
        }));
    }
    
    if (findings.length === 0) {
        findings.push(new Paragraph({
            children: [new TextRun("No significant concerns identified in agency measures.")],
            spacing: { after: 180 }
        }));
    }
    
    return findings;
}

function generateRecommendationParagraphs(recommendations) {
    const paragraphs = [];
    
    recommendations.forEach((rec, idx) => {
        // Priority indicator
        const priorityColor = rec.priority === 'HIGH' ? 'F44336' : 'FF9800';
        paragraphs.push(
            new Paragraph({
                children: [
                    new TextRun({ text: `[${rec.priority} PRIORITY] `, bold: true, color: priorityColor }),
                    new TextRun({ text: rec.title, bold: true, size: 24 })
                ],
                spacing: { before: 240, after: 120 }
            })
        );
        
        // Description
        paragraphs.push(
            new Paragraph({
                children: [
                    new TextRun({ text: "Finding: ", bold: true }),
                    new TextRun(rec.description)
                ],
                spacing: { after: 120 }
            })
        );
        
        // Action
        paragraphs.push(
            new Paragraph({
                children: [
                    new TextRun({ text: "Intervention: ", bold: true }),
                    new TextRun(rec.action)
                ],
                spacing: { after: 240 }
            })
        );
    });
    
    return paragraphs;
}

app.post('/generate-report', async (req, res) => {
    try {
        const data = req.body;
        
        // Calculate scores
        const scores = calculateLayerScores(data);
        
        // Generate recommendations
        const recommendations = generateRecommendations(scores, data);
        
        // Create document
        const doc = createReportDocument(data, scores, recommendations);
        
        // Generate buffer
        const buffer = await Packer.toBuffer(doc);
        
        // Send file
        const filename = `Executive_Frame_Report_${data.participantName.replace(/\s+/g, '_')}_${data.assessmentDate}.docx`;
        res.setHeader('Content-Type', 'application/vnd.openxmlformats-officedocument.wordprocessingml.document');
        res.setHeader('Content-Disposition', `attachment; filename="${filename}"`);
        res.send(buffer);
        
    } catch (error) {
        console.error('Error generating report:', error);
        res.status(500).json({ error: 'Failed to generate report', details: error.message });
    }
});

const PORT = process.env.PORT || 3000;
app.listen(PORT, () => {
    console.log(`Executive Frame Assessment Tool running on http://localhost:${PORT}`);
    console.log(`Open executive-frame-assessment.html in your browser to begin assessment`);
});
