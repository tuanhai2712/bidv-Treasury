package com.example.demo;

import net.lingala.zip4j.ZipFile;
import net.lingala.zip4j.model.ZipParameters;
import net.lingala.zip4j.model.enums.EncryptionMethod;
import org.springframework.stereotype.Service;

import java.io.File;
import java.util.Collections;

@Service
public class FileEncryptorService {

    public File encryptFile(File inputFile, String password) throws Exception {
        String zipFilePath = inputFile.getParent() + "/protected.zip";

        ZipParameters parameters = new ZipParameters();
        parameters.setEncryptFiles(true);
        parameters.setEncryptionMethod(EncryptionMethod.ZIP_STANDARD);

        ZipFile zipFile = new ZipFile(zipFilePath, password.toCharArray());
        zipFile.addFiles(Collections.singletonList(inputFile), parameters);

        return new File(zipFilePath);
    }
}
