// aiService.js
const { GoogleGenerativeAI } = require("@google/generative-ai");
const { GoogleAIFileManager } = require("@google/generative-ai/server");
const fs = require('fs');

/**
 * Procesa documentos pesados usando Gemini File API.
 * Ideal para Oficina Técnica (Planos, Metrados pesados, EETT).
 */
async function analyzeWithAI(files, systemInstruction, grupo) {
    const fileManager = new GoogleAIFileManager(process.env.GEMINI_API_KEY);
    const genAI = new GoogleGenerativeAI(process.env.GEMINI_API_KEY);
    
    // Usamos gemini-2.5-pro (estable en 2026) para el análisis complejo
    const model = genAI.getGenerativeModel({ 
        model: "gemini-2.5-pro", 
        systemInstruction: systemInstruction 
    });

    const uploadedFiles = [];

    try {
        // 1. Subida a Gemini File API
        for (const file of files) {
            if (!file.path) {
                throw new Error(`Falta 'file.path'. Asegúrate de que server.js use multer.diskStorage()`);
            }

            console.log(`[FileAPI] Subiendo: ${file.originalname}...`);
            const uploadResult = await fileManager.uploadFile(file.path, {
                mimeType: file.mimetype,
                displayName: file.originalname,
            });
            uploadedFiles.push(uploadResult.file);
        }

        // 2. Polling: Esperar a que los archivos estén 'ACTIVE'
        // Vital para PDFs de cientos de páginas o planos complejos
        for (const file of uploadedFiles) {
            let remoteFile = await fileManager.getFile(file.name);
            while (remoteFile.state === "PROCESSING") {
                process.stdout.write(".");
                await new Promise((resolve) => setTimeout(resolve, 3000));
                remoteFile = await fileManager.getFile(file.name);
            }
            if (remoteFile.state !== "ACTIVE") {
                throw new Error(`Archivo ${file.name} falló: ${remoteFile.state}`);
            }
        }
        console.log("\n[FileAPI] Archivos listos para análisis.");

        // 3. Llamada Multimodal a la IA
        // Enviamos las URIs de los archivos subidos, no el texto extraído manualmente
        const result = await model.generateContent([
            { text: `Realiza un análisis técnico y contractual del grupo ${grupo}. Identifica incompatibilidades críticas.` },
            ...uploadedFiles.map(f => ({
                fileData: { mimeType: f.mimeType, fileUri: f.uri }
            }))
        ]);

        const responseText = result.response.text();

        // 4. Limpieza y parseo de JSON
        const jsonMatch = responseText.match(/\{[\s\S]*\}/);
        if (!jsonMatch) throw new Error("La IA no devolvió un JSON válido.");
        
        return JSON.parse(jsonMatch[0]);

    } catch (error) {
        console.error("Error en aiService (File API):", error);
        throw error;
    } finally {
        // 5. Limpieza en la Nube (Google) - MANDATORIO
        for (const file of uploadedFiles) {
            try {
                await fileManager.deleteFile(file.name);
                console.log(`[FileAPI] Eliminado de la nube: ${file.name}`);
            } catch (delErr) {
                console.warn(`[FileAPI] No se pudo borrar ${file.name}:`, delErr.message);
            }
        }

        // 6. Limpieza Local (Servidor)
        for (const file of files) {
            if (file.path && fs.existsSync(file.path)) {
                fs.unlinkSync(file.path);
                console.log(`[Local] Archivo temporal borrado: ${file.originalname}`);
            }
        }
    }
}

module.exports = { analyzeWithAI };
