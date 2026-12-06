/*
 * NanoXLSX4j is a small Java library to write and read XLSX (Microsoft Excel 2007 or newer) files in an easy and
 * native way
 * Copyright Raphael Stoeckli © 2026
 * This library is licensed under the MIT License.
 * You find a copy of the license in project folder or on: http://opensource.org/licenses/MIT
 */

package ch.rabanti.nanoxlsx4j.writer.internal.structures;

import ch.rabanti.nanoxlsx4j.internal.discovery.RelationshipInfo;
import ch.rabanti.nanoxlsx4j.internal.interfaces.writer.PluginPackageRelationship;

import java.util.ArrayList;
import java.util.Comparator;
import java.util.List;

/**
 * Class to manage package parts of a XLSX file to be written
 *
 * <p>Remarks: This class is only for internal use. Use the high level API (e.g. class Workbook) to manipulate data and
 * create Excel files</p>
 */
public class PackagePartDefinition {

// Static fields
    /**
     * Package part definition index (for sorting), designated to the workbook
     */
    public static final int WORKBOOK_PACKAGE_PART_INDEX = 0;
    /**
     * Package part definition start index (for sorting), designated for metadata and other root parts
     */
    public static final int METADATA_PACKAGE_PART_START_INDEX = 1000;
    /**
     * Package part definition start index (for sorting), designated for worksheet parts. These numbers shall not be
     * used for other instances until {@link #POST_WORkSHEET_PACKAGE_PART_START_INDEX}
     */
    public static final int WORKSHEET_PACKAGE_PART_START_INDEX = 10000;
    /**
     * Package part definition start index (for sorting), designated for other non-root package parts
     */
    public static final int POST_WORkSHEET_PACKAGE_PART_START_INDEX = 2000000;
// Enums

    /**
     * Enum to define the relation ID of package parts
     */
    public enum PackagePartType {
        /**
         * Package part is a root part (e.g. workbook, metadata)
         */
        ROOT,
        /**
         * Package part is a worksheet
         */
        WORKSHEET,
        /**
         * Package part is a non-root part (e.g. style, sharedStrings)
         */
        OTHER,
    }
// ----

    private DocumentPath path;
    private PackagePartType partType;
    private int orderNumber;
    private String contentType;
    private String relationshipType;
    private String uniquePackagePartIndex;
    private List<PackagePartRelationshipDefinition> Relationships;

    /**
     * Gets the document path of the package part
     *
     * @return Document path
     */
    public DocumentPath getPath() {
        return path;
    }

    /**
     * Gets the type of the package part, used for handling differentiation
     *
     * @return Type of the package part
     */
    public PackagePartType getPartType() {
        return partType;
    }

    /**
     * Gets the order number during registration. The order number can be used to place package part into specific
     * orders and therefore to enforce specific rIDs for the XML part
     *
     * @return Order number
     */
    public int getOrderNumber() {
        return orderNumber;
    }

    /**
     * Gets the content type of the target file of the part (usually kind of XML)
     *
     * @return Content
     */
    public String getContentType() {
        return contentType;
    }

    /**
     * Gets the schema URL of the target file of the part (usually kind of XML schema)
     *
     * @return Schema URL
     */
    public String getRelationshipType() {
        return relationshipType;
    }

    /**
     * Gets the optional unique index that associates a queued writer with this package part
     *
     * @return Unique index
     */
    public String getUniquePackagePartIndex() {
        return uniquePackagePartIndex;
    }

    /**
     * Gets the relationships owned by this package part
     *
     * @return List of relationships
     */
    public List<PackagePartRelationshipDefinition> getRelationships() {
        return Relationships;
    }

    /**
     * Constructor with common fields, without defined relationships
     *
     * @param type              Type of the package part, used for handling differentiation
     * @param orderNumber       Order number during registration
     * @param fileNameInPackage Relative file name of the target file of the package part, without path
     * @param pathInPackage     Relative path to the file of the package part
     * @param contentType       Content type of the target file of the part (usually kind of XML)
     * @param relationshipType  Schema URL of the target file of the part (usually kind of XML schema)
     */
    public PackagePartDefinition(
            PackagePartType type, int orderNumber, String fileNameInPackage, String pathInPackage, String contentType,
            String relationshipType
    ) {
        this(type, orderNumber, new DocumentPath(fileNameInPackage, pathInPackage), contentType, relationshipType);
    }

    /**
     * Constructor with definition of a document path
     *
     * @param type             Type of the package part, used for handling differentiation
     * @param orderNumber      Order number during registration
     * @param documentPath     Document path with all relevant file and path information
     * @param contentType      Content type of the target file of the part (usually kind of XML)
     * @param relationshipType Schema URL of the target file of the part (usually kind of XML schema)
     */
    public PackagePartDefinition(
            PackagePartType type, int orderNumber, DocumentPath documentPath, String contentType,
            String relationshipType
    ) {
        this(type, orderNumber, documentPath, contentType, relationshipType, null);
    }

    /**
     * Constructor with a unique package part index for queued plug-ins
     *
     * @param type                   Type of the package part, used for handling differentiation
     * @param orderNumber            Order number during registration
     * @param documentPath           Document path with all relevant file and path information
     * @param contentType            Content type of the target file of the part (usually kind of XML)
     * @param relationshipType       Schema URL of the target file of the part (usually kind of XML schema)
     * @param uniquePackagePartIndex Unique index used by a queued writer to select this package part
     */
    public PackagePartDefinition(
            PackagePartType type, int orderNumber, DocumentPath documentPath, String contentType,
            String relationshipType, String uniquePackagePartIndex
    ) {
        this(type, orderNumber, documentPath, contentType, relationshipType, uniquePackagePartIndex, null);

    }

    /**
     * Constructor with a unique package part index and relationships for queued plug-ins
     *
     * @param type                   Type of the package part, used for handling differentiation
     * @param orderNumber            Order number during registration
     * @param documentPath           Document path with all relevant file and path information
     * @param contentType            Content type of the target file of the part (usually kind of XML)
     * @param relationshipType       Schema URL of the target file of the part (usually kind of XML schema)
     * @param uniquePackagePartIndex Unique index used by a queued writer to select this package part
     * @param relationships          Relationships owned by this package part
     */
    public PackagePartDefinition(
            PackagePartType type, int orderNumber, DocumentPath documentPath, String contentType,
            String relationshipType, String uniquePackagePartIndex, List<PluginPackageRelationship> relationships
    ) {
        this.partType = type;
        this.orderNumber = orderNumber;
        this.path = documentPath;
        this.contentType = contentType;
        this.relationshipType = relationshipType;
        this.uniquePackagePartIndex = uniquePackagePartIndex;
        this.Relationships = relationships == null
                ? new ArrayList<>()
                : relationships.stream().map(PackagePartRelationshipDefinition::new).toList();
    }

    /**
     * Function to get the zero-based index of a worksheet
     *
     * <p>Remarks: This method should only be used if the package part represents a worksheet. It will return invalid
     * indices otherwise</p>
     *
     * @return Zero-based index of the worksheet, represented by this package part
     */
    public int getWorksheetIndex() {
        return this.orderNumber - WORKSHEET_PACKAGE_PART_START_INDEX;
    }

    /**
     * Static method to sort a list of package part definitions, based on the order number
     *
     * @param packagePartDefinitions List to sort
     * @return Sorted list
     */
    public static List<PackagePartDefinition> sort(List<PackagePartDefinition> packagePartDefinitions) {
        return packagePartDefinitions.stream().sorted(Comparator.comparingInt(PackagePartDefinition::getOrderNumber))
                .toList();
    }

    /**
     * Snapshot of a relationship owned by a package part
     */
    public static final class PackagePartRelationshipDefinition {
        private String relationshipId;
        private String relationshipType;
        private String target;
        private RelationshipInfo.TargetMode TargetMode;

        public String getRelationshipId() {
            return relationshipId;
        }

        public String getRelationshipType() {
            return relationshipType;
        }

        public String getTarget() {
            return target;
        }

        public RelationshipInfo.TargetMode getTargetMode() {
            return TargetMode;
        }

        PackagePartRelationshipDefinition(PluginPackageRelationship relationship) {
            relationshipId = relationship.getRelationshipId();
            relationshipType = relationship.getRelationshipType();
            target = relationship.getTarget();
            TargetMode = relationship.getTargetMode();
        }
    }

}
