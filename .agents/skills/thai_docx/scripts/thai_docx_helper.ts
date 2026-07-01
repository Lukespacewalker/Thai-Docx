import { TextRun } from "docx";

/**
 * Creates an array of TextRun objects for a given text containing both Thai and non-Thai characters.
 * This ensures Word spell-checks both languages correctly using their respective dictionaries.
 * 
 * @param text The mixed language string (e.g., "สวัสดี Hello")
 * @param fontName The Thai font name (e.g., "TH Sarabun New")
 * @returns Array of TextRun objects that can be passed to Paragraph's children
 */
export function getMixedTextRuns(text: string, fontName: string = "TH Sarabun New"): TextRun[] {
    const runs: TextRun[] = [];
    
    // Split the text by Thai character blocks
    // This regex matches one or more Thai characters and keeps them as separate items in the list
    const chunks = text.split(/([\u0E00-\u0E7F]+)/);

    for (const chunk of chunks) {
        if (!chunk) continue;

        const isThai = /[\u0E00-\u0E7F]/.test(chunk);
        
        const runOptions: any = {
            text: chunk,
            font: isThai ? {
                name: fontName,
                cs: fontName, // Set Complex Script font
            } : {
                name: fontName,
            }
        };

        // If the chunk contains Thai characters, apply the Thai language properties
        if (isThai) {
            runOptions.language = {
                value: "th-TH",   // Primary language
                bidi: "th-TH"     // Complex script language
            };
        }

        runs.push(new TextRun(runOptions));
    }
    
    return runs;
}
